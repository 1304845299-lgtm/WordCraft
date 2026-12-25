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
            return string.Format("{0} + {1} | {2}({3:0.#}pt) | {4} | {5} | {6}{7}",
                FontEastAsia, FontAscii, ChineseTypography.PtToChineseLabel(FontSizePt), FontSizePt,
                ls, ind, align, Bold ? " | 加粗" : "");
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
}
