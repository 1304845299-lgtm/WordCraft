using System;
using System.Collections.Generic;

namespace WordCraft
{
    public enum SelectionKind
    {
        Empty,
        Body,
        Heading,
        Table,
        Image,
        MultiPara
    }

    public class DiagnosticItem
    {
        public string Code { get; set; }
        public string Message { get; set; }
        public int Count { get; set; }

        public DiagnosticItem()
        {
            Code = "";
            Message = "";
            Count = 0;
        }
    }

    public class SelectionSnapshot
    {
        public SelectionKind Kind { get; set; }
        public string KindLabel { get; set; }
        public string PreviewText { get; set; }
        public int ChineseCharCount { get; set; }
        public int EnglishWordCount { get; set; }
        public int TotalCharCount { get; set; }
        public int ParagraphCount { get; set; }
        public string FontEastAsia { get; set; }
        public string FontAscii { get; set; }
        public double FontSizePt { get; set; }
        public string FontSizeLabel { get; set; }
        public bool Bold { get; set; }
        public string AlignmentLabel { get; set; }
        public double FirstLineChars { get; set; }
        public string LineSpacingLabel { get; set; }
        public bool InTable { get; set; }
        public int TableColCount { get; set; }
        public double[] TableColPercents { get; set; }
        public bool HasImage { get; set; }
        public double ImageWidthCm { get; set; }
        public bool TrackChangesOn { get; set; }
        public List<DiagnosticItem> Diagnostics { get; set; }

        public SelectionSnapshot()
        {
            Kind = SelectionKind.Empty;
            KindLabel = "光标";
            PreviewText = "";
            FontEastAsia = "";
            FontAscii = "";
            FontSizeLabel = "";
            AlignmentLabel = "";
            LineSpacingLabel = "";
            TableColPercents = new double[0];
            Diagnostics = new List<DiagnosticItem>();
        }
    }

    public class RulerState
    {
        public double FirstLineChars { get; set; }
        public double HangingChars { get; set; }
        public double LeftChars { get; set; }
        public double RightChars { get; set; }
        public double SpaceBeforePt { get; set; }
        public double SpaceAfterPt { get; set; }
        public string LineSpacingRule { get; set; } // "multiple" or "exact"
        public double LineSpacingValue { get; set; }
        public double TopMarginCm { get; set; }
        public double BottomMarginCm { get; set; }
        public double LeftMarginCm { get; set; }
        public double RightMarginCm { get; set; }
        public double HeaderDistCm { get; set; }
        public double FooterDistCm { get; set; }
        public bool InTable { get; set; }
        public double[] TableColPercents { get; set; }
        public double TableHeaderRowHeightCm { get; set; }
        public double TableDataRowHeightCm { get; set; }
        public bool HasImage { get; set; }
        public double ImageWidthCm { get; set; }

        public RulerState()
        {
            LineSpacingRule = "multiple";
            LineSpacingValue = 1.5;
            TopMarginCm = 2.54;
            BottomMarginCm = 2.54;
            LeftMarginCm = 3.17;
            RightMarginCm = 3.17;
            HeaderDistCm = 1.5;
            FooterDistCm = 1.75;
            TableColPercents = new double[0];
            TableHeaderRowHeightCm = 0.85;
            TableDataRowHeightCm = 0.65;
            ImageWidthCm = 14.0;
        }
    }

    public class StyleRuleSpec
    {
        public string FontEastAsia { get; set; }
        public string FontAscii { get; set; }
        public double FontSizePt { get; set; }
        public bool Bold { get; set; }
        public bool Italic { get; set; }
        public int Alignment { get; set; } // 0=left, 1=center, 2=right, 3=justify
        public string LineSpacingRule { get; set; } // "multiple" or "exact"
        public double LineSpacingValue { get; set; }
        public double SpaceBeforePt { get; set; }
        public double SpaceAfterPt { get; set; }
        public double FirstLineChars { get; set; }
        public double HangingChars { get; set; }

        public StyleRuleSpec()
        {
            FontEastAsia = "宋体";
            FontAscii = "Times New Roman";
            FontSizePt = 12.0;
            Alignment = 3;
            LineSpacingRule = "multiple";
            LineSpacingValue = 1.5;
            SpaceBeforePt = 0;
            SpaceAfterPt = 0;
            FirstLineChars = 2.0;
            HangingChars = 0.0;
        }

        public string ToSummary()
        {
            string align = Alignment == 1 ? "居中" : Alignment == 2 ? "右对齐" : Alignment == 3 ? "两端对齐" : "左对齐";
            string ls = LineSpacingRule == "exact"
                ? string.Format("固定{0:0.#}磅", LineSpacingValue)
                : string.Format("{0:0.##}倍行距", LineSpacingValue);
            string ind = HangingChars > 0
                ? string.Format("悬挂{0:0.#}字", HangingChars)
                : FirstLineChars > 0 ? string.Format("首行{0:0.#}字", FirstLineChars) : "无缩进";
            string spInfo = SpaceAfterPt > 0.05
                ? string.Format("段前{0:0.#}磅/段后{1:0.#}磅", SpaceBeforePt, SpaceAfterPt)
                : string.Format("段前{0:0.#}磅", SpaceBeforePt);
            return string.Format("{0} + {1} | {2}({3:0.#}pt) | {4} | {5} | {6} | {7}{8}",
                FontEastAsia, FontAscii, ChineseTypography.PtToChineseLabel(FontSizePt), FontSizePt,
                ls, spInfo, ind, align, Bold ? " | 加粗" : "");
        }
    }

    public class DocumentTemplate
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public string Source { get; set; } // "builtin" | "docx" | "active_doc" | "custom"
        public string Description { get; set; }
        public double TopMarginCm { get; set; }
        public double BottomMarginCm { get; set; }
        public double LeftMarginCm { get; set; }
        public double RightMarginCm { get; set; }
        public double HeaderDistCm { get; set; }
        public double FooterDistCm { get; set; }
        public StyleRuleSpec Title { get; set; }
        public StyleRuleSpec Heading1 { get; set; }
        public StyleRuleSpec Heading2 { get; set; }
        public StyleRuleSpec Heading3 { get; set; }
        public StyleRuleSpec Body { get; set; }
        public bool ThreeLineTables { get; set; }

        public DocumentTemplate()
        {
            Id = Guid.NewGuid().ToString("N");
            Name = "未命名模板";
            Source = "custom";
            Description = "";
            TopMarginCm = 2.54;
            BottomMarginCm = 2.54;
            LeftMarginCm = 3.17;
            RightMarginCm = 3.17;
            HeaderDistCm = 1.5;
            FooterDistCm = 1.75;
            Title = new StyleRuleSpec();
            Heading1 = new StyleRuleSpec();
            Heading2 = new StyleRuleSpec();
            Heading3 = new StyleRuleSpec();
            Body = new StyleRuleSpec();
            ThreeLineTables = true;
        }
    }

    public class CustomQuickStyle
    {
        public string Id { get; set; }
        public string Name { get; set; }
        public StyleRuleSpec Spec { get; set; }

        public CustomQuickStyle()
        {
            Id = Guid.NewGuid().ToString("N");
            Name = "自定义样式";
            Spec = new StyleRuleSpec();
        }
    }

    public class ReferenceItem
    {
        public string Id { get; set; }
        public string Doi { get; set; }
        public string Authors { get; set; }
        public string Title { get; set; }
        public string Journal { get; set; }
        public string Year { get; set; }
        public string Volume { get; set; }
        public string Issue { get; set; }
        public string Pages { get; set; }
        public string EntryType { get; set; } // "J", "C", "M", "EB/OL"
        public string RawText { get; set; }
        public bool IsUserAdded { get; set; }

        public ReferenceItem()
        {
            Id = Guid.NewGuid().ToString("N");
            Doi = "";
            Authors = "";
            Title = "";
            Journal = "";
            Year = "";
            Volume = "";
            Issue = "";
            Pages = "";
            EntryType = "J";
            RawText = "";
            IsUserAdded = false;
        }
    }

    public class ImageAssetItem
    {
        public string Id { get; set; }
        public string FilePath { get; set; }
        public string Caption { get; set; }
        public double WidthCm { get; set; }

        public ImageAssetItem()
        {
            Id = Guid.NewGuid().ToString("N");
            FilePath = "";
            Caption = "图题说明";
            WidthCm = 14.0;
        }
    }

    public class TableAssetItem
    {
        public string Id { get; set; }
        public string Caption { get; set; }
        public string[] Headers { get; set; }
        public List<string[]> Rows { get; set; }

        public TableAssetItem()
        {
            Id = Guid.NewGuid().ToString("N");
            Caption = "三线表标题";
            Headers = new string[0];
            Rows = new List<string[]>();
        }
    }

    public class DocumentAssetDrafts
    {
        public List<ReferenceItem> ReferenceDrafts { get; set; }
        public List<ImageAssetItem> Images { get; set; }
        public List<TableAssetItem> Tables { get; set; }

        public DocumentAssetDrafts()
        {
            ReferenceDrafts = new List<ReferenceItem>();
            Images = new List<ImageAssetItem>();
            Tables = new List<TableAssetItem>();
        }
    }

    public class DocumentObjectItem
    {
        public string Kind { get; set; } // "figure", "table", or "equation"
        public string Label { get; set; } // "图 1" / "表 1" / "(1)"
        public string FullText { get; set; }
        public int ParagraphIndex { get; set; }
        public int RangeStart { get; set; }
        public int LabelStart { get; set; }
        public int LabelEnd { get; set; }

        public DocumentObjectItem()
        {
            Kind = "figure";
            Label = "";
            FullText = "";
            ParagraphIndex = 1;
            RangeStart = 0;
            LabelStart = -1;
            LabelEnd = -1;
        }
    }

    public class NavOutlineItem
    {
        public int ParagraphIndex { get; set; }
        public int RangeStart { get; set; }
        public string Kind { get; set; } // "title", "h1", "h2", "h3", "figure", "table"
        public int Level { get; set; } // 0=title/other, 1/2/3=heading level
        public string DisplayText { get; set; }
        public string StyleName { get; set; }

        public NavOutlineItem()
        {
            ParagraphIndex = 1;
            RangeStart = 0;
            Kind = "h1";
            Level = 1;
            DisplayText = "";
            StyleName = "";
        }
    }

    public class TocTemplateSpec
    {
        public string Name { get; set; }
        public string TitleText { get; set; }
        public string TitleFontEa { get; set; }
        public string TitleFontAscii { get; set; }
        public double TitleSizePt { get; set; }
        public bool TitleBold { get; set; }
        public int TitleAlign { get; set; } // 0=left, 1=center
        public int MaxLevel { get; set; } // 1..3
        public int LeaderStyle { get; set; } // 1=dots, 2=dashes, 0=none
        public bool RightAlignPageNumbers { get; set; }
        public string Level1FontEa { get; set; }
        public double Level1SizePt { get; set; }
        public bool Level1Bold { get; set; }
        public string Level2FontEa { get; set; }
        public double Level2SizePt { get; set; }
        public string Level3FontEa { get; set; }
        public double Level3SizePt { get; set; }
        public double LineSpacingMultiple { get; set; }
        public bool InsertPageBreakAfter { get; set; }

        public TocTemplateSpec()
        {
            Name = "中文学术论文标准目录";
            TitleText = "目  录";
            TitleFontEa = "黑体";
            TitleFontAscii = "Times New Roman";
            TitleSizePt = 16.0;
            TitleBold = true;
            TitleAlign = 1;
            MaxLevel = 3;
            LeaderStyle = 1;
            RightAlignPageNumbers = true;
            Level1FontEa = "黑体";
            Level1SizePt = 12.0;
            Level1Bold = true;
            Level2FontEa = "宋体";
            Level2SizePt = 12.0;
            Level3FontEa = "宋体";
            Level3SizePt = 12.0;
            LineSpacingMultiple = 1.5;
            InsertPageBreakAfter = true;
        }
    }

    public class CoverBlockSpec
    {
        public List<KeyValuePair<string, string>> Fields { get; set; }
        public int LabelAlign { get; set; } // 4=distribute, 2=right, 0=left
        public double UnderlineWidthCm { get; set; }
        public double RowHeightCm { get; set; }
        public string FontEa { get; set; }
        public string FontAscii { get; set; }
        public double FontSizePt { get; set; }
        public bool ValueCentered { get; set; }
        public bool WithColon { get; set; }
        public double LeftOffsetCm { get; set; } // <0 = auto-center, >=0 = explicit left offset from left margin
        public double LabelWidthCm { get; set; } // <=0 = auto-calc, >0 = explicit col 1 width

        public CoverBlockSpec()
        {
            Fields = new List<KeyValuePair<string, string>>();
            LabelAlign = 4;
            UnderlineWidthCm = 6.5;
            RowHeightCm = 1.0;
            FontEa = "宋体";
            FontAscii = "Times New Roman";
            FontSizePt = 14.0;
            ValueCentered = true;
            WithColon = true;
            LeftOffsetCm = -1.0;
            LabelWidthCm = 0.0;
        }
    }

    public class InlineTabSegment
    {
        public string Prefix { get; set; }
        public double EndCm { get; set; }
        public string Suffix { get; set; }

        public InlineTabSegment()
        {
            Prefix = "";
            EndCm = 5.0;
            Suffix = "";
        }

        public InlineTabSegment(string prefix, double endCm, string suffix)
        {
            Prefix = prefix ?? "";
            EndCm = endCm;
            Suffix = suffix ?? "";
        }
    }

    public class HeaderFooterSpec
    {
        public string HeaderText { get; set; }
        public int HeaderAlign { get; set; } // 0=left, 1=center, 2=right
        public string HeaderBorderStyle { get; set; } // "single" | "double" | "thick_thin" | "none"
        public double HeaderFontSizePt { get; set; }
        public string FooterText { get; set; }
        public string PageNumberStyle { get; set; } // "dash" | "plain" | "cn" | "cn_total" | "slash" | "none"
        public int FooterAlign { get; set; } // 0=left, 1=center, 2=right
        public bool DifferentFirstPage { get; set; }
        public bool ApplyAllSections { get; set; }
        public bool ExcludeCoverPageNumber { get; set; }
        public string LogoFilePath { get; set; }
        public double LogoHeightCm { get; set; }
        public string LogoPosition { get; set; } // "left" | "right" | "center"

        public HeaderFooterSpec()
        {
            HeaderText = "";
            HeaderAlign = 1;
            HeaderBorderStyle = "single";
            HeaderFontSizePt = 9.0;
            FooterText = "";
            PageNumberStyle = "dash";
            FooterAlign = 1;
            DifferentFirstPage = true;
            ApplyAllSections = true;
            ExcludeCoverPageNumber = false;
            LogoFilePath = "";
            LogoHeightCm = 1.0;
            LogoPosition = "left";
        }
    }

    public class FakeCitationItem
    {
        public string Kind { get; set; } // "bib" | "figure" | "table" | "equation"
        public string RawText { get; set; }
        public string ContextPreview { get; set; }
        public int RangeStart { get; set; }
        public int RangeEnd { get; set; }
        public List<int> TargetNumbers { get; set; }
        public bool IsRangeGroup { get; set; }
        public string TargetKey { get; set; }
        public string EqPrefix { get; set; } // "式" or "公式"
        public bool CanConvert { get; set; }
        public string TargetPreview { get; set; }
        public int TargetRangeStart { get; set; }
        public int TargetRangeEnd { get; set; }
        public bool IsConverted { get; set; }
        public bool IsIgnored { get; set; }

        public FakeCitationItem()
        {
            Kind = "bib";
            RawText = "";
            ContextPreview = "";
            RangeStart = 0;
            RangeEnd = 0;
            TargetNumbers = new List<int>();
            IsRangeGroup = false;
            TargetKey = "";
            EqPrefix = "式";
            CanConvert = false;
            TargetPreview = "";
            TargetRangeStart = -1;
            TargetRangeEnd = -1;
            IsConverted = false;
            IsIgnored = false;
        }
    }

    public class CitationAuditItem
    {
        public string Kind { get; set; } // "figure" | "table" | "equation" | "bib"
        public string DetectedRole { get; set; } // "target" | "citation"
        public string ConfirmedRole { get; set; } // "target" | "citation" | "ignore"
        public bool IsSuspicious { get; set; }
        public string SuspiciousReason { get; set; }
        public string RawText { get; set; }
        public string OriginalNumber { get; set; }
        public string ConfirmedNumber { get; set; }
        public string ContextPreview { get; set; }
        public string FullParagraphText { get; set; }
        public int RangeStart { get; set; }
        public int RangeEnd { get; set; }
        public int LabelStart { get; set; }
        public int LabelEnd { get; set; }
        public int ParaStart { get; set; }
        public int ParaEnd { get; set; }
        public int TargetRangeStart { get; set; }
        public int TargetRangeEnd { get; set; }
        public string TargetPreview { get; set; }
        public string EqPrefix { get; set; }
        public List<int> TargetNumbers { get; set; }
        public bool IsRangeGroup { get; set; }
        public bool CanConvert { get; set; }
        public bool IsApplied { get; set; }
        public bool IsUserConfirmed { get; set; }
        public bool IsManual { get; set; }
        public string LinkedBookmarkName { get; set; }

        public CitationAuditItem()
        {
            Kind = "figure";
            DetectedRole = "citation";
            ConfirmedRole = "citation";
            IsSuspicious = false;
            SuspiciousReason = "";
            RawText = "";
            OriginalNumber = "";
            ConfirmedNumber = "";
            ContextPreview = "";
            FullParagraphText = "";
            RangeStart = 0;
            RangeEnd = 0;
            LabelStart = -1;
            LabelEnd = -1;
            ParaStart = -1;
            ParaEnd = -1;
            TargetRangeStart = -1;
            TargetRangeEnd = -1;
            TargetPreview = "";
            EqPrefix = "式";
            TargetNumbers = new List<int>();
            IsRangeGroup = false;
            CanConvert = false;
            IsApplied = false;
            IsUserConfirmed = false;
            IsManual = false;
            LinkedBookmarkName = "";
        }
    }

    public class UserSettings
    {
        public bool AutoCitationAuditEnabled { get; set; }

        public UserSettings()
        {
            AutoCitationAuditEnabled = false;
        }
    }
}
