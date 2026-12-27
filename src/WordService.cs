using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;

namespace WordCraft
{
    public class WordService
    {
        private readonly dynamic _app;

        // Word COM constants (avoid PIA dependency)
        private const int WdAlignLeft = 0;
        private const int WdAlignCenter = 1;
        private const int WdAlignRight = 2;
        private const int WdAlignJustify = 3;
        private const int WdAlignDistribute = 4;
        private const int WdLineSpaceSingle = 0;
        private const int WdLineSpaceMultiple = 5;
        private const int WdLineSpaceExactly = 4;
        private const int WdLineStyleNone = 0;
        private const int WdLineStyleSingle = 1;
        private const int WdLineStyleDouble = 7;
        private const int WdLineStyleThickThinSmallGap = 11;
        private const int WdLineWidth050pt = 4;
        private const int WdLineWidth075pt = 6;
        private const int WdLineWidth150pt = 12;
        private const int WdBorderTop = -1;
        private const int WdBorderLeft = -2;
        private const int WdBorderBottom = -3;
        private const int WdBorderRight = -4;
        private const int WdBorderHorizontal = -5;
        private const int WdBorderVertical = -6;
        private const int WdCellAlignVerticalTop = 0;
        private const int WdCellAlignVerticalCenter = 1;
        private const int WdCellAlignVerticalBottom = 3;
        private const int WdColorAutomatic = -16777216;
        private const int WdWithInTable = 12;
        private const int WdCollapseEnd = 0;
        private const int WdCollapseStart = 1;
        private const int WdFieldRef = 3;
        private const int WdExportFormatPDF = 17;
        private const int WdStyleHeading1 = -2;
        private const int WdStyleHeading2 = -3;
        private const int WdStyleHeading3 = -4;
        private const int WdStyleNormal = -1;
        private const int WdStyleTitle = -63;
        private const int WdStyleTOC1 = -20;
        private const int WdStyleTOC2 = -21;
        private const int WdStyleTOC3 = -22;
        private const int WdHeaderFooterPrimary = 1;
        private const int WdHeaderFooterFirstPage = 2;
        private const int WdFieldEmpty = -1;
        private const int WdFieldPage = 33;
        private const int WdFieldNumPages = 26;
        private const int WdTabAlignLeft = 0;
        private const int WdTabAlignCenter = 1;
        private const int WdTabAlignRight = 2;
        private const int WdTabLeaderLines = 3;
        private const int WdPageBreak = 7;
        private const int WdOMathDisplay = 0;
        private const int WdOMathInline = 1;
        private const int WdPreferredWidthPercent = 2;
        private const int WdPreferredWidthPoints = 3;
        private const int WdAutoFitFixed = 0;
        private const int WdAdjustNone = 0;

        public WordService(object application)
        {
            _app = application;
        }

        private bool HasActiveDocument()
        {
            try
            {
                return _app != null && _app.Documents != null && (int)_app.Documents.Count > 0;
            }
            catch
            {
                return false;
            }
        }

        public bool GetTrackChanges()
        {
            try
            {
                if (!HasActiveDocument()) return false;
                return (bool)_app.ActiveDocument.TrackRevisions;
            }
            catch
            {
                return false;
            }
        }

        public void SetTrackChanges(bool enabled)
        {
            if (!HasActiveDocument()) return;
            _app.ActiveDocument.TrackRevisions = enabled;
        }

        private double CmToPt(double cm)
        {
            return cm * 28.3464567;
        }

        private double PtToCm(double pt)
        {
            return pt / 28.3464567;
        }

        private void ExecuteUndoable(string label, bool enableTrackChanges, Action<dynamic> action)
        {
            ExecuteUndoable(label, enableTrackChanges, false, action);
        }

        private void ExecuteUndoable(string label, bool enableTrackChanges, bool batchMode, Action<dynamic> action)
        {
            if (!HasActiveDocument()) throw new InvalidOperationException("当前没有打开的 Word 文档。");
            dynamic doc = _app.ActiveDocument;
            dynamic undo = null;
            bool startedUndo = false;
            bool prevTrack = false;
            bool prevScreenUpdating = true;
            bool changedScreenUpdating = false;
            bool prevPagination = true;
            bool changedPagination = false;
            try
            {
                prevTrack = (bool)doc.TrackRevisions;
                if (enableTrackChanges && !prevTrack)
                {
                    doc.TrackRevisions = true;
                }
                try
                {
                    prevScreenUpdating = (bool)_app.ScreenUpdating;
                    if (prevScreenUpdating)
                    {
                        _app.ScreenUpdating = false;
                        changedScreenUpdating = true;
                    }
                }
                catch { }
                if (batchMode)
                {
                    try
                    {
                        prevPagination = (bool)_app.Options.Pagination;
                        if (prevPagination)
                        {
                            _app.Options.Pagination = false;
                            changedPagination = true;
                        }
                    }
                    catch { }
                }
                try
                {
                    undo = _app.UndoRecord;
                    undo.StartCustomRecord("智排: " + label);
                    startedUndo = true;
                }
                catch
                {
                    startedUndo = false;
                }

                action(doc);
            }
            finally
            {
                if (startedUndo && undo != null)
                {
                    try { undo.EndCustomRecord(); } catch { }
                }
                if (changedPagination)
                {
                    try { _app.Options.Pagination = prevPagination; } catch { }
                }
                if (changedScreenUpdating)
                {
                    try { _app.ScreenUpdating = prevScreenUpdating; } catch { }
                    try { _app.ScreenRefresh(); } catch { }
                }
            }
        }

        private bool IsRangeInTableFast(dynamic range)
        {
            try
            {
                return (int)range.Tables.Count > 0;
            }
            catch
            {
                return false;
            }
        }

        private dynamic GetParagraphAtRangeStart(dynamic doc, int rangeStart)
        {
            int maxPos = 0;
            try { maxPos = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1); } catch { maxPos = 0; }
            int pos = Math.Max(0, Math.Min(rangeStart, maxPos));
            return doc.Range(pos, pos).Paragraphs[1];
        }

        public string GetSelectionSignature()
        {
            try
            {
                if (!HasActiveDocument()) return "none";
                dynamic sel = _app.Selection;
                int s = 0;
                int e = 0;
                int stype = 0;
                try { s = (int)sel.Start; e = (int)sel.End; } catch { }
                try { stype = Convert.ToInt32(sel.Type); } catch { }
                bool tr = (bool)_app.ActiveDocument.TrackRevisions;
                return s + ":" + e + ":" + stype + ":" + (tr ? "1" : "0");
            }
            catch
            {
                return "err";
            }
        }

        private bool TryDetectSelectedImage(dynamic sel, int selLen, out double widthCm)
        {
            widthCm = 0.0;
            try
            {
                if (sel.InlineShapes != null && (int)sel.InlineShapes.Count > 0)
                {
                    widthCm = Math.Round(PtToCm(Convert.ToDouble(sel.InlineShapes[1].Width)), 2);
                    return true;
                }
            }
            catch { }
            try
            {
                if (sel.ShapeRange != null && (int)sel.ShapeRange.Count > 0)
                {
                    widthCm = Math.Round(PtToCm(Convert.ToDouble(sel.ShapeRange[1].Width)), 2);
                    return true;
                }
            }
            catch { }
            if (selLen <= 2)
            {
                try
                {
                    dynamic pShapes = sel.Paragraphs[1].Range.InlineShapes;
                    if (pShapes != null && (int)pShapes.Count > 0)
                    {
                        widthCm = Math.Round(PtToCm(Convert.ToDouble(pShapes[1].Width)), 2);
                        return true;
                    }
                }
                catch { }
            }
            return false;
        }

        public SelectionSnapshot InspectSelection()
        {
            SelectionSnapshot snap = new SelectionSnapshot();
            if (!HasActiveDocument())
            {
                snap.KindLabel = "无文档";
                return snap;
            }

            dynamic doc = _app.ActiveDocument;
            dynamic sel = _app.Selection;
            snap.TrackChangesOn = (bool)doc.TrackRevisions;

            int selStart = 0;
            int selEnd = 0;
            try
            {
                selStart = Convert.ToInt32(sel.Start);
                selEnd = Convert.ToInt32(sel.End);
            }
            catch { }
            int selLen = Math.Max(0, selEnd - selStart);

            try { snap.InTable = IsRangeInTableFast(sel.Range); } catch { snap.InTable = false; }

            // Large selection guard: avoid reading huge strings, Paragraphs.Count, or running Regex on UI thread
            if (selLen > 4000)
            {
                string preview = "";
                try
                {
                    int pvEnd = Math.Min(selEnd, selStart + 200);
                    preview = Convert.ToString(doc.Range(selStart, pvEnd).Text) ?? "";
                }
                catch { }
                string pvClean = preview.Replace("\r", " ").Replace("\a", "").Trim();
                snap.PreviewText = pvClean.Length > 80 ? pvClean.Substring(0, 80) + "…" : pvClean;
                snap.TotalCharCount = selLen;
                snap.Kind = SelectionKind.MultiPara;
                snap.KindLabel = string.Format("大选区 (约 {0} 字)", selLen);
                snap.FontSizeLabel = "混合";
                snap.LineSpacingLabel = "混合";
                snap.AlignmentLabel = "混合";
                return snap;
            }

            string text = "";
            try { text = Convert.ToString(sel.Text) ?? ""; } catch { text = ""; }
            string cleanPreview = text.Replace("\r", " ").Replace("\a", "").Trim();
            snap.PreviewText = cleanPreview.Length > 80 ? cleanPreview.Substring(0, 80) + "…" : cleanPreview;
            snap.ChineseCharCount = ChineseTypography.CountChineseChars(text);
            snap.EnglishWordCount = ChineseTypography.CountEnglishWords(text);
            snap.TotalCharCount = text.Replace("\r", "").Replace("\a", "").Length;

            try { snap.ParagraphCount = selLen == 0 ? 1 : (int)sel.Paragraphs.Count; } catch { snap.ParagraphCount = 1; }

            if (selLen <= 10 || text.IndexOf('\u0001') >= 0)
            {
                double imgW;
                if (TryDetectSelectedImage(sel, selLen, out imgW))
                {
                    snap.HasImage = true;
                    snap.ImageWidthCm = imgW;
                }
            }

            if (snap.InTable)
            {
                try
                {
                    dynamic tbl = sel.Tables[1];
                    int colCount = (int)tbl.Columns.Count;
                    snap.TableColCount = colCount;
                    if (colCount > 0 && colCount <= 12)
                    {
                        double[] widths = new double[colCount];
                        double sum = 0;
                        bool okCols = true;
                        for (int c = 1; c <= colCount; c++)
                        {
                            double w = 0;
                            try { w = Convert.ToDouble(tbl.Columns[c].Width); }
                            catch { okCols = false; break; }
                            if (w <= 0) w = 1.0;
                            widths[c - 1] = w;
                            sum += w;
                        }
                        if (okCols && sum > 0)
                        {
                            double[] pcts = new double[colCount];
                            for (int c = 0; c < colCount; c++)
                            {
                                pcts[c] = Math.Round((widths[c] / sum) * 100.0, 1);
                            }
                            snap.TableColPercents = pcts;
                        }
                    }
                }
                catch { }
            }

            try
            {
                dynamic f = sel.Font;
                string ea = Convert.ToString(f.NameFarEast) ?? "";
                string asc = Convert.ToString(f.NameAscii) ?? "";
                if (ea.Length == 0) ea = Convert.ToString(f.Name) ?? "";
                if (asc.Length == 0) asc = ea;
                snap.FontEastAsia = ea;
                snap.FontAscii = asc;
                double sz = 0;
                try { sz = Convert.ToDouble(f.Size); } catch { sz = 0; }
                if (sz > 0 && sz < 500)
                {
                    snap.FontSizePt = sz;
                    snap.FontSizeLabel = ChineseTypography.PtToChineseLabel(sz);
                }
                else
                {
                    snap.FontSizeLabel = "混合";
                }
                try { snap.Bold = Convert.ToInt32(f.Bold) == -1; } catch { }
            }
            catch { }

            try
            {
                dynamic pf = sel.ParagraphFormat;
                int align = Convert.ToInt32(pf.Alignment);
                snap.AlignmentLabel = align == 1 ? "居中" : align == 2 ? "右对齐" : align == 3 ? "两端" : "左对齐";
                double flChars = 0;
                try { flChars = Convert.ToDouble(pf.CharacterUnitFirstLineIndent); } catch { flChars = 0; }
                snap.FirstLineChars = Math.Round(flChars, 1);

                int rule = Convert.ToInt32(pf.LineSpacingRule);
                double ls = Convert.ToDouble(pf.LineSpacing);
                if (rule == WdLineSpaceExactly) snap.LineSpacingLabel = string.Format("固定{0:0.#}磅", ls);
                else if (rule == WdLineSpaceSingle) snap.LineSpacingLabel = "单倍";
                else snap.LineSpacingLabel = string.Format("{0:0.##}倍", ls / 12.0);
            }
            catch { }

            // Determine SelectionKind
            string paraText = "";
            try { paraText = Convert.ToString(sel.Paragraphs[1].Range.Text) ?? ""; } catch { }
            string trimmedPara = paraText.Replace("\r", "").Replace("\a", "").Trim();

            if (snap.HasImage && snap.TotalCharCount <= 2)
            {
                snap.Kind = SelectionKind.Image;
                snap.KindLabel = "图片";
            }
            else if (snap.InTable)
            {
                snap.Kind = SelectionKind.Table;
                snap.KindLabel = "表格";
            }
            else if (selLen == 0)
            {
                snap.Kind = SelectionKind.Empty;
                snap.KindLabel = "光标";
            }
            else if (snap.ParagraphCount > 1)
            {
                snap.Kind = SelectionKind.MultiPara;
                snap.KindLabel = "多段 (" + snap.ParagraphCount + "段)";
            }
            else if (ChineseTypography.LooksLikeHeading(trimmedPara))
            {
                snap.Kind = SelectionKind.Heading;
                snap.KindLabel = "疑似标题";
            }
            else
            {
                snap.Kind = SelectionKind.Body;
                snap.KindLabel = "正文";
            }

            // Diagnostics on selected text, or current paragraph when cursor-only (NOTE: Word returns 1 char for sel.Text when collapsed!)
            string diagSource = "";
            if (selLen > 0 && text.Length > 0)
            {
                diagSource = text;
            }
            else if (paraText.Length > 0 && paraText.Length <= 4000)
            {
                diagSource = paraText.EndsWith("\r") ? paraText.Substring(0, paraText.Length - 1) : paraText;
            }

            if (diagSource.Length > 0 && !snap.InTable && selLen <= 4000)
            {
                int fakeIndent = Regex.Matches(diagSource, @"(?:^|\r)(?:[ \t\u3000]{2,})").Count;
                if (fakeIndent > 0)
                {
                    DiagnosticItem d = new DiagnosticItem();
                    d.Code = "fake_indent";
                    d.Count = fakeIndent;
                    d.Message = fakeIndent + "处段首空格缩进";
                    snap.Diagnostics.Add(d);
                }

                int multiSpace = Regex.Matches(diagSource, @"[ ]{2,}").Count;
                if (multiSpace > 0)
                {
                    DiagnosticItem d = new DiagnosticItem();
                    d.Code = "multi_space";
                    d.Count = multiSpace;
                    d.Message = multiSpace + "处连续空格";
                    snap.Diagnostics.Add(d);
                }

                if (ChineseTypography.CountChineseChars(diagSource) > 0)
                {
                    string diagNoUrls = Regex.Replace(diagSource, @"https?://[^\s\u4e00-\u9fff()（）""“”]+|www\.[^\s\u4e00-\u9fff()（）""“”]+|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}", "");
                    int enPunct = Regex.Matches(diagNoUrls, @"(?<=[\u4e00-\u9fff）”）])[,;:?!]|(?<!\d)[,;:?!](?=[\u4e00-\u9fff])").Count;
                    if (enPunct > 0)
                    {
                        DiagnosticItem d = new DiagnosticItem();
                        d.Code = "en_punct";
                        d.Count = enPunct;
                        d.Message = enPunct + "处中文混用英文标点";
                        snap.Diagnostics.Add(d);
                    }
                }

                int softBreak = Regex.Matches(diagSource, "\v").Count;
                if (softBreak > 0)
                {
                    DiagnosticItem d = new DiagnosticItem();
                    d.Code = "soft_break";
                    d.Count = softBreak;
                    d.Message = softBreak + "处软回车";
                    snap.Diagnostics.Add(d);
                }
            }

            if (snap.HasImage && Math.Abs(snap.FirstLineChars) > 0.1)
            {
                DiagnosticItem d = new DiagnosticItem();
                d.Code = "img_indent";
                d.Count = 1;
                d.Message = "图片段落带有首行缩进（会导致视觉偏右）";
                snap.Diagnostics.Add(d);
            }

            return snap;
        }

        public RulerState GetRulerState()
        {
            RulerState rs = new RulerState();
            if (!HasActiveDocument()) return rs;

            dynamic doc = _app.ActiveDocument;
            dynamic sel = _app.Selection;
            try
            {
                dynamic pf = sel.ParagraphFormat;
                rs.FirstLineChars = SafeDouble(delegate { return Convert.ToDouble(pf.CharacterUnitFirstLineIndent); }, 0);
                if (rs.FirstLineChars < 0)
                {
                    rs.HangingChars = -rs.FirstLineChars;
                    rs.FirstLineChars = 0;
                }
                rs.LeftChars = SafeDouble(delegate { return Convert.ToDouble(pf.CharacterUnitLeftIndent); }, 0);
                rs.RightChars = SafeDouble(delegate { return Convert.ToDouble(pf.CharacterUnitRightIndent); }, 0);
                rs.SpaceBeforePt = SafeDouble(delegate { return Convert.ToDouble(pf.SpaceBefore); }, 0);
                rs.SpaceAfterPt = SafeDouble(delegate { return Convert.ToDouble(pf.SpaceAfter); }, 0);

                int rule = Convert.ToInt32(pf.LineSpacingRule);
                double ls = Convert.ToDouble(pf.LineSpacing);
                if (rule == WdLineSpaceExactly)
                {
                    rs.LineSpacingRule = "exact";
                    rs.LineSpacingValue = Math.Round(ls, 1);
                }
                else
                {
                    rs.LineSpacingRule = "multiple";
                    rs.LineSpacingValue = Math.Round(Math.Max(0.5, ls / 12.0), 2);
                }
            }
            catch { }

            try
            {
                dynamic ps = doc.PageSetup;
                rs.TopMarginCm = Math.Round(PtToCm(Convert.ToDouble(ps.TopMargin)), 2);
                rs.BottomMarginCm = Math.Round(PtToCm(Convert.ToDouble(ps.BottomMargin)), 2);
                rs.LeftMarginCm = Math.Round(PtToCm(Convert.ToDouble(ps.LeftMargin)), 2);
                rs.RightMarginCm = Math.Round(PtToCm(Convert.ToDouble(ps.RightMargin)), 2);
                rs.HeaderDistCm = Math.Round(PtToCm(Convert.ToDouble(ps.HeaderDistance)), 2);
                rs.FooterDistCm = Math.Round(PtToCm(Convert.ToDouble(ps.FooterDistance)), 2);
            }
            catch { }

            try
            {
                rs.InTable = IsRangeInTableFast(sel.Range);
                if (rs.InTable)
                {
                    dynamic tbl = sel.Tables[1];
                    try
                    {
                        int count = (int)tbl.Columns.Count;
                        if (count > 0 && count <= 12)
                        {
                            double[] ws = new double[count];
                            double sum = 0;
                            bool okCols = true;
                            for (int i = 1; i <= count; i++)
                            {
                                double w = 0;
                                try { w = Convert.ToDouble(tbl.Columns[i].Width); }
                                catch { okCols = false; break; }
                                if (w <= 0) w = 1.0;
                                ws[i - 1] = w;
                                sum += w;
                            }
                            if (okCols && sum > 0)
                            {
                                double[] pcts = new double[count];
                                for (int i = 0; i < count; i++) pcts[i] = Math.Round((ws[i] / sum) * 100.0, 1);
                                rs.TableColPercents = pcts;
                            }
                        }
                    }
                    catch { }

                    try
                    {
                        double hh = SafeDouble(delegate { return Convert.ToDouble(tbl.Rows[1].Height); }, CmToPt(0.85));
                        if (hh > 2 && hh < 400) rs.TableHeaderRowHeightCm = Math.Round(PtToCm(hh), 2);
                        if ((int)tbl.Rows.Count >= 2)
                        {
                            double dh = SafeDouble(delegate { return Convert.ToDouble(tbl.Rows[2].Height); }, CmToPt(0.65));
                            if (dh > 2 && dh < 400) rs.TableDataRowHeightCm = Math.Round(PtToCm(dh), 2);
                        }
                    }
                    catch { }
                }
            }
            catch { }

            double imgW;
            if (TryDetectSelectedImage(sel, 0, out imgW))
            {
                rs.HasImage = true;
                rs.ImageWidthCm = imgW;
            }

            return rs;
        }

        private double SafeDouble(Func<double> fn, double fallback)
        {
            try
            {
                double v = fn();
                if (double.IsNaN(v) || double.IsInfinity(v) || v > 100000 || v < -100000) return fallback;
                return v;
            }
            catch
            {
                return fallback;
            }
        }

        public void ApplyParagraphIndent(double firstLineChars, double hangingChars, double leftChars, double rightChars)
        {
            ExecuteUndoable("调整段落缩进", false, delegate(dynamic doc)
            {
                dynamic pf = _app.Selection.ParagraphFormat;
                pf.CharacterUnitLeftIndent = (float)leftChars;
                pf.CharacterUnitRightIndent = (float)rightChars;
                if (hangingChars > 0)
                {
                    pf.CharacterUnitFirstLineIndent = (float)(-hangingChars);
                }
                else
                {
                    pf.CharacterUnitFirstLineIndent = (float)firstLineChars;
                }
            });
        }

        public void ApplyParagraphSpacing(double beforePt, double afterPt, string lineRule, double lineVal)
        {
            ExecuteUndoable("调整行距段距", false, delegate(dynamic doc)
            {
                dynamic pf = _app.Selection.ParagraphFormat;
                pf.SpaceBefore = (float)Math.Max(0, beforePt);
                pf.SpaceAfter = (float)Math.Max(0, afterPt);
                if (lineRule == "exact")
                {
                    pf.LineSpacingRule = WdLineSpaceExactly;
                    pf.LineSpacing = (float)Math.Max(6, lineVal);
                }
                else
                {
                    pf.LineSpacingRule = WdLineSpaceMultiple;
                    pf.LineSpacing = (float)(Math.Max(0.5, lineVal) * 12.0);
                }
            });
        }

        public void SyncCurrentParagraphRulerToSimilar()
        {
            ExecuteUndoable("同步标尺到全文同类段落", false, true, delegate(dynamic doc)
            {
                dynamic selPf = _app.Selection.ParagraphFormat;
                string styleName = "";
                try { styleName = Convert.ToString(_app.Selection.Paragraphs[1].Style.NameLocal); } catch { }
                float left = (float)selPf.CharacterUnitLeftIndent;
                float right = (float)selPf.CharacterUnitRightIndent;
                float first = (float)selPf.CharacterUnitFirstLineIndent;
                float before = (float)selPf.SpaceBefore;
                float after = (float)selPf.SpaceAfter;
                int rule = Convert.ToInt32(selPf.LineSpacingRule);
                float ls = (float)selPf.LineSpacing;

                foreach (dynamic p in doc.Paragraphs)
                {
                    try
                    {
                        dynamic r = p.Range;
                        if (IsRangeInTableFast(r)) continue;
                        string curStyle = Convert.ToString(p.Style.NameLocal);
                        if (styleName.Length > 0 && curStyle != styleName) continue;
                        dynamic pf = r.ParagraphFormat;
                        pf.CharacterUnitLeftIndent = left;
                        pf.CharacterUnitRightIndent = right;
                        pf.CharacterUnitFirstLineIndent = first;
                        pf.SpaceBefore = before;
                        pf.SpaceAfter = after;
                        pf.LineSpacingRule = rule;
                        pf.LineSpacing = ls;
                    }
                    catch { }
                }
            });
        }

        public void ApplyPageMarginsCm(double top, double bottom, double left, double right, double headerCm, double footerCm)
        {
            ExecuteUndoable("设置页边距", false, delegate(dynamic doc)
            {
                dynamic ps = doc.PageSetup;
                ps.TopMargin = (float)CmToPt(top);
                ps.BottomMargin = (float)CmToPt(bottom);
                ps.LeftMargin = (float)CmToPt(left);
                ps.RightMargin = (float)CmToPt(right);
                ps.HeaderDistance = (float)CmToPt(headerCm);
                ps.FooterDistance = (float)CmToPt(footerCm);
            });
        }

        public void ApplyTableColumnPercents(double[] percents)
        {
            if (percents == null || percents.Length == 0) return;
            ExecuteUndoable("调整表格列宽", false, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                if (!(bool)sel.Information(WdWithInTable)) throw new InvalidOperationException("请先将光标放入表格中。");
                dynamic tbl = sel.Tables[1];
                int colCount = (int)tbl.Columns.Count;
                if (percents.Length != colCount) return;

                double sumPct = 0;
                for (int i = 0; i < percents.Length; i++) sumPct += Math.Max(3.0, percents[i]);

                dynamic ps = doc.PageSetup;
                double usableWidthPt = Convert.ToDouble(ps.PageWidth) - Convert.ToDouble(ps.LeftMargin) - Convert.ToDouble(ps.RightMargin);
                if (usableWidthPt <= 100) usableWidthPt = CmToPt(15.0);

                tbl.AllowAutoFit = false;
                for (int i = 0; i < colCount; i++)
                {
                    double w = usableWidthPt * (Math.Max(3.0, percents[i]) / sumPct);
                    try { tbl.Columns[i + 1].SetWidth((float)w, 0); }
                    catch { tbl.Columns[i + 1].Width = (float)w; }
                }
            });
        }

        private static void ResizeShapeProportionally(dynamic shape, float targetW)
        {
            if (targetW < 10f) targetW = 10f;
            float oldW = 0f;
            float oldH = 0f;
            try { oldW = Convert.ToSingle(shape.Width); } catch { }
            try { oldH = Convert.ToSingle(shape.Height); } catch { }

            if (oldW > 0.5f && oldH > 0.5f)
            {
                float targetH = oldH * (targetW / oldW);
                try { shape.LockAspectRatio = 0; } catch { }
                shape.Width = targetW;
                shape.Height = targetH;
                try { shape.LockAspectRatio = -1; } catch { }
            }
            else
            {
                try { shape.LockAspectRatio = -1; } catch { }
                shape.Width = targetW;
            }
        }

        public void ApplySelectedImageWidthCm(double widthCm, bool centerAndClearIndent)
        {
            ExecuteUndoable("调整图片尺寸", false, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                float targetW = (float)CmToPt(Math.Max(1.0, widthCm));
                bool resized = false;

                try
                {
                    if (sel.InlineShapes != null && (int)sel.InlineShapes.Count > 0)
                    {
                        for (int i = 1; i <= (int)sel.InlineShapes.Count; i++)
                        {
                            dynamic shape = sel.InlineShapes[i];
                            ResizeShapeProportionally(shape, targetW);
                            if (centerAndClearIndent)
                            {
                                dynamic pf = shape.Range.ParagraphFormat;
                                pf.CharacterUnitFirstLineIndent = 0f;
                                pf.FirstLineIndent = 0f;
                                pf.CharacterUnitLeftIndent = 0f;
                                pf.Alignment = WdAlignCenter;
                            }
                            resized = true;
                        }
                    }
                }
                catch { }

                if (!resized)
                {
                    try
                    {
                        if (sel.ShapeRange != null && (int)sel.ShapeRange.Count > 0)
                        {
                            for (int i = 1; i <= (int)sel.ShapeRange.Count; i++)
                            {
                                dynamic shape = sel.ShapeRange[i];
                                ResizeShapeProportionally(shape, targetW);
                                resized = true;
                            }
                        }
                    }
                    catch { }
                }

                if (!resized)
                {
                    try
                    {
                        dynamic pShapes = sel.Paragraphs[1].Range.InlineShapes;
                        if (pShapes != null && (int)pShapes.Count > 0)
                        {
                            for (int i = 1; i <= (int)pShapes.Count; i++)
                            {
                                dynamic shape = pShapes[i];
                                ResizeShapeProportionally(shape, targetW);
                                if (centerAndClearIndent)
                                {
                                    dynamic pf = shape.Range.ParagraphFormat;
                                    pf.CharacterUnitFirstLineIndent = 0f;
                                    pf.FirstLineIndent = 0f;
                                    pf.CharacterUnitLeftIndent = 0f;
                                    pf.Alignment = WdAlignCenter;
                                }
                                resized = true;
                            }
                        }
                    }
                    catch { }
                }

                if (!resized)
                {
                    throw new InvalidOperationException("请先选中一张图片。");
                }
            });
        }

        public void TransformSelectedText(string label, Func<string, string> transform, bool track)
        {
            ExecuteUndoable(label, track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                int selStart = Convert.ToInt32(sel.Start);
                int selEnd = Convert.ToInt32(sel.End);
                string raw = Convert.ToString(sel.Text) ?? "";
                if (raw.Length == 0 || selEnd <= selStart)
                {
                    throw new InvalidOperationException("请先选中需要处理的文字。");
                }
                if (raw.EndsWith("\r") && selEnd > selStart)
                {
                    // CRITICAL: Exclude trailing paragraph mark from range so Word never merges with/inherits the next paragraph's style
                    dynamic editRange = doc.Range(selStart, selEnd - 1);
                    string input = raw.Substring(0, raw.Length - 1);
                    string output = transform(input);
                    if (output.EndsWith("\r")) output = output.Substring(0, output.Length - 1);
                    editRange.Text = output;
                }
                else
                {
                    sel.Text = transform(raw);
                }
            });
        }

        public void FixDiagnosticsOnSelection(bool track)
        {
            ExecuteUndoable("一键修复选区问题", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                bool hasImg = false;
                try { hasImg = sel.InlineShapes != null && (int)sel.InlineShapes.Count > 0; } catch { }
                if (hasImg)
                {
                    for (int i = 1; i <= (int)sel.InlineShapes.Count; i++)
                    {
                        dynamic pf = sel.InlineShapes[i].Range.ParagraphFormat;
                        pf.CharacterUnitFirstLineIndent = 0f;
                        pf.FirstLineIndent = 0f;
                        pf.Alignment = WdAlignCenter;
                    }
                }

                int selStart = Convert.ToInt32(sel.Start);
                int selEnd = Convert.ToInt32(sel.End);
                int editStart = selStart;
                int editEnd = selEnd;

                if (selEnd <= selStart)
                {
                    // Cursor-only: repair the current paragraph, excluding its trailing paragraph mark
                    try
                    {
                        dynamic curP = sel.Paragraphs[1];
                        int pStart = Convert.ToInt32(curP.Range.Start);
                        int pEnd = Convert.ToInt32(curP.Range.End);
                        editStart = pStart;
                        editEnd = Math.Max(pStart, pEnd - 1);
                    }
                    catch { return; }
                }
                else
                {
                    string rawSel = Convert.ToString(sel.Text) ?? "";
                    if (rawSel.EndsWith("\r"))
                    {
                        // CRITICAL: Exclude trailing paragraph mark so this paragraph keeps its own style/indent/KeepWithNext
                        editEnd = Math.Max(selStart, selEnd - 1);
                    }
                }

                if (editEnd <= editStart) return;
                dynamic editRange = doc.Range(editStart, editEnd);
                if (IsRangeInTableFast(editRange)) return;

                string core = Convert.ToString(editRange.Text) ?? "";
                if (core.Replace("\r", "").Trim().Length > 0)
                {
                    bool hadFakeIndent = Regex.IsMatch(core, @"(?:^|\r)[ \t\u3000]{2,}");
                    string cleaned = ChineseTypography.CleanSpacesAndBlankLines(core);
                    cleaned = ChineseTypography.NormalizeChinesePunctuation(cleaned);
                    editRange.Text = cleaned;
                    if (hadFakeIndent)
                    {
                        editRange.ParagraphFormat.CharacterUnitFirstLineIndent = 2.0f;
                    }
                }
            });
        }

        public void ApplyDualFontToSelection(string eastAsia, string ascii, double? sizePt, bool? bold, bool track)
        {
            ExecuteUndoable("设置中西文字体", track, delegate(dynamic doc)
            {
                dynamic f = _app.Selection.Font;
                if (!string.IsNullOrEmpty(eastAsia)) f.NameFarEast = eastAsia;
                if (!string.IsNullOrEmpty(ascii))
                {
                    f.NameAscii = ascii;
                    f.NameOther = ascii;
                }
                if (sizePt.HasValue && sizePt.Value > 0) f.Size = (float)sizePt.Value;
                if (bold.HasValue) f.Bold = bold.Value ? -1 : 0;
            });
        }

        private void ApplyStyleSpecToRange(dynamic range, StyleRuleSpec spec)
        {
            if (spec == null) return;
            dynamic f = range.Font;
            if (!string.IsNullOrEmpty(spec.FontEastAsia)) f.NameFarEast = spec.FontEastAsia;
            if (!string.IsNullOrEmpty(spec.FontAscii))
            {
                f.NameAscii = spec.FontAscii;
                f.NameOther = spec.FontAscii;
            }
            if (spec.FontSizePt > 0) f.Size = (float)spec.FontSizePt;
            f.Bold = spec.Bold ? -1 : 0;
            f.Italic = spec.Italic ? -1 : 0;

            dynamic pf = range.ParagraphFormat;
            pf.Alignment = spec.Alignment;
            pf.SpaceBefore = (float)Math.Max(0, spec.SpaceBeforePt);
            pf.SpaceAfter = (float)Math.Max(0, spec.SpaceAfterPt);
            if (spec.LineSpacingRule == "exact")
            {
                pf.LineSpacingRule = WdLineSpaceExactly;
                pf.LineSpacing = (float)Math.Max(6, spec.LineSpacingValue);
            }
            else
            {
                pf.LineSpacingRule = WdLineSpaceMultiple;
                pf.LineSpacing = (float)(Math.Max(0.5, spec.LineSpacingValue) * 12.0);
            }
            // Explicitly clear ALL prior indent fields so Word never retains leftover indentation
            pf.LeftIndent = 0f;
            pf.RightIndent = 0f;
            pf.FirstLineIndent = 0f;
            pf.CharacterUnitLeftIndent = 0f;
            pf.CharacterUnitRightIndent = 0f;
            if (spec.HangingChars > 0)
            {
                pf.CharacterUnitLeftIndent = (float)spec.HangingChars;
                pf.CharacterUnitFirstLineIndent = (float)(-spec.HangingChars);
            }
            else
            {
                pf.CharacterUnitFirstLineIndent = (float)spec.FirstLineChars;
            }
        }

        private void SyncBuiltinStyle(dynamic doc, int styleConst, StyleRuleSpec spec)
        {
            if (spec == null) return;
            try
            {
                dynamic st = doc.Styles[styleConst];
                dynamic f = st.Font;
                if (!string.IsNullOrEmpty(spec.FontEastAsia)) f.NameFarEast = spec.FontEastAsia;
                if (!string.IsNullOrEmpty(spec.FontAscii))
                {
                    f.NameAscii = spec.FontAscii;
                    f.NameOther = spec.FontAscii;
                }
                if (spec.FontSizePt > 0) f.Size = (float)spec.FontSizePt;
                f.Bold = spec.Bold ? -1 : 0;
                f.Italic = spec.Italic ? -1 : 0;

                dynamic pf = st.ParagraphFormat;
                pf.Alignment = spec.Alignment;
                pf.SpaceBefore = (float)Math.Max(0, spec.SpaceBeforePt);
                pf.SpaceAfter = (float)Math.Max(0, spec.SpaceAfterPt);
                if (spec.LineSpacingRule == "exact")
                {
                    pf.LineSpacingRule = WdLineSpaceExactly;
                    pf.LineSpacing = (float)Math.Max(6, spec.LineSpacingValue);
                }
                else
                {
                    pf.LineSpacingRule = WdLineSpaceMultiple;
                    pf.LineSpacing = (float)(Math.Max(0.5, spec.LineSpacingValue) * 12.0);
                }
                pf.LeftIndent = 0f;
                pf.RightIndent = 0f;
                pf.FirstLineIndent = 0f;
                pf.CharacterUnitLeftIndent = 0f;
                pf.CharacterUnitRightIndent = 0f;
                if (spec.HangingChars > 0)
                {
                    pf.CharacterUnitLeftIndent = (float)spec.HangingChars;
                    pf.CharacterUnitFirstLineIndent = (float)(-spec.HangingChars);
                }
                else
                {
                    pf.CharacterUnitFirstLineIndent = (float)spec.FirstLineChars;
                }
            }
            catch { }
        }

        private int GetHeadingLevelFromParagraph(dynamic p, string trimmedText)
        {
            try
            {
                int ol = Convert.ToInt32(p.OutlineLevel);
                if (ol >= 1 && ol <= 3) return ol;
            }
            catch { }
            try
            {
                string st = (Convert.ToString(p.Style.NameLocal) ?? "").Trim().ToLowerInvariant();
                if (st == "heading 1" || st == "标题 1" || st == "标题1") return 1;
                if (st == "heading 2" || st == "标题 2" || st == "标题2") return 2;
                if (st == "heading 3" || st == "标题 3" || st == "标题3") return 3;
            }
            catch { }
            return ChineseTypography.DetectHeadingLevel(trimmedText);
        }

        private int GetExplicitHeadingLevel(dynamic p)
        {
            try
            {
                int ol = Convert.ToInt32(p.OutlineLevel);
                if (ol >= 1 && ol <= 3) return ol;
                if (ol == 10) return 0; // wdOutlineLevelBodyText — skip slow Style.NameLocal COM call
            }
            catch { }
            try
            {
                string st = (Convert.ToString(p.Style.NameLocal) ?? "").Trim().ToLowerInvariant();
                if (st == "heading 1" || st == "标题 1" || st == "标题1") return 1;
                if (st == "heading 2" || st == "标题 2" || st == "标题2") return 2;
                if (st == "heading 3" || st == "标题 3" || st == "标题3") return 3;
            }
            catch { }
            return 0;
        }

        private class FoundParagraphInfo
        {
            public int RangeStart;
            public int Level; // 0=title, 1..3=heading, 101=figure, 102=table
            public string Text;
            public dynamic Paragraph;
            public dynamic Range;
        }

        private List<FoundParagraphInfo> FindExplicitHeadingsFast(dynamic doc)
        {
            List<FoundParagraphInfo> results = new List<FoundParagraphInfo>();
            int docEnd = 0;
            try { docEnd = Convert.ToInt32(doc.Content.End); } catch { return results; }
            if (docEnd <= 1) return results;

            HashSet<int> seenStarts = new HashSet<int>();
            for (int ol = 1; ol <= 3; ol++)
            {
                try
                {
                    dynamic r = doc.Range(0, docEnd);
                    dynamic f = r.Find;
                    f.ClearFormatting();
                    f.Text = "";
                    f.Forward = true;
                    f.Wrap = 0; // wdFindStop
                    f.Format = true;
                    f.ParagraphFormat.OutlineLevel = ol;

                    int lastEnd = -1;
                    while ((bool)f.Execute())
                    {
                        try
                        {
                            foreach (dynamic mp in r.Paragraphs)
                            {
                                dynamic mpr = mp.Range;
                                string rawText = Convert.ToString(mpr.Text) ?? "";
                                if (rawText.IndexOf('\a') >= 0) continue;
                                if (IsRangeInTableFast(mpr)) continue;
                                string t = rawText.Replace("\r", "").Trim();
                                if (t.Length == 0) continue;
                                int rs = Convert.ToInt32(mpr.Start);
                                if (seenStarts.Add(rs))
                                {
                                    FoundParagraphInfo info = new FoundParagraphInfo();
                                    info.RangeStart = rs;
                                    info.Level = ol;
                                    info.Text = t;
                                    info.Paragraph = mp;
                                    info.Range = mpr;
                                    results.Add(info);
                                }
                            }
                        }
                        catch { }

                        int nextStart = Convert.ToInt32(r.End);
                        if (nextStart <= lastEnd || nextStart >= docEnd - 1) break;
                        lastEnd = nextStart;
                        r.SetRange(nextStart, docEnd);
                    }
                }
                catch { }
            }

            results.Sort(delegate(FoundParagraphInfo a, FoundParagraphInfo b)
            {
                return a.RangeStart.CompareTo(b.RangeStart);
            });
            return results;
        }

        private List<string> ExtractCleanNonTableLines(dynamic doc, out int nonEmptyCount)
        {
            List<string> lines = new List<string>();
            nonEmptyCount = 0;
            string fullText = "";
            try { fullText = Convert.ToString(doc.Content.Text) ?? ""; } catch { return lines; }

            int len = fullText.Length;
            int pos = 0;
            while (pos < len)
            {
                int rIdx = fullText.IndexOf('\r', pos);
                if (rIdx < 0)
                {
                    string tail = fullText.Substring(pos);
                    if (tail.IndexOf('\a') < 0 && tail.IndexOf('\u0001') < 0)
                    {
                        string t = tail.Trim();
                        if (t.Length > 0) lines.Add(t);
                    }
                    break;
                }
                // Consume table cell/row terminator \r\a cleanly so \a never bleeds onto the next paragraph!
                if (rIdx + 1 < len && fullText[rIdx + 1] == '\a')
                {
                    pos = rIdx + 2;
                    continue;
                }
                string raw = fullText.Substring(pos, rIdx - pos);
                pos = rIdx + 1;
                if (raw.Length == 0 || raw.IndexOf('\a') >= 0 || raw.IndexOf('\u0001') >= 0) continue;
                string trimmed = raw.Trim();
                if (trimmed.Length == 0) continue;
                lines.Add(trimmed);
            }
            nonEmptyCount = lines.Count;
            return lines;
        }

        private static string BuildSafeFindQuery(string text)
        {
            if (string.IsNullOrEmpty(text)) return "";
            // Truncate before any control character (< 32) so Word Find never fails
            int ctrlIdx = -1;
            for (int i = 0; i < text.Length; i++)
            {
                if (text[i] < 32) { ctrlIdx = i; break; }
            }
            string clean = ctrlIdx >= 0 ? text.Substring(0, ctrlIdx).Trim() : text;
            if (clean.Length == 0) return "";
            string query = clean.Replace("^", "^^");
            if (query.Length > 200)
            {
                query = query.Substring(0, 200);
                // Avoid cutting a "^^" escape pair in half
                int trailingCarets = 0;
                for (int i = query.Length - 1; i >= 0 && query[i] == '^'; i--) trailingCarets++;
                if ((trailingCarets % 2) == 1) query = query.Substring(0, query.Length - 1);
            }
            return query;
        }

        private List<FoundParagraphInfo> LocateCandidateLinesFast(dynamic doc, List<KeyValuePair<int, string>> orderedCandidates)
        {
            List<FoundParagraphInfo> matched = new List<FoundParagraphInfo>();
            if (orderedCandidates == null || orderedCandidates.Count == 0) return matched;
            int docEnd = 0;
            try { docEnd = Convert.ToInt32(doc.Content.End); } catch { return matched; }
            if (docEnd <= 1) return matched;

            int searchStart = 0;
            for (int i = 0; i < orderedCandidates.Count; i++)
            {
                int tag = orderedCandidates[i].Key;
                string cand = orderedCandidates[i].Value;
                if (string.IsNullOrEmpty(cand) || searchStart >= docEnd - 1) continue;
                string query = BuildSafeFindQuery(cand);
                if (query.Length == 0) continue;

                try
                {
                    dynamic fr = doc.Range(searchStart, docEnd);
                    dynamic f = fr.Find;
                    f.ClearFormatting();
                    f.Text = query;
                    f.Forward = true;
                    f.Wrap = 0; // wdFindStop
                    f.Format = false;
                    f.MatchWildcards = false;
                    f.MatchCase = true;

                    int guardLastEnd = -1;
                    while ((bool)f.Execute())
                    {
                        int fEnd = Convert.ToInt32(fr.End);
                        dynamic mp = fr.Paragraphs[1];
                        dynamic mpr = mp.Range;
                        string pt = (Convert.ToString(mpr.Text) ?? "").Replace("\r", "").Trim();
                        if (pt == cand && !IsRangeInTableFast(mpr))
                        {
                            FoundParagraphInfo info = new FoundParagraphInfo();
                            info.RangeStart = Convert.ToInt32(mpr.Start);
                            info.Level = tag;
                            info.Text = pt;
                            info.Paragraph = mp;
                            info.Range = mpr;
                            matched.Add(info);
                            searchStart = Convert.ToInt32(mpr.End);
                            break;
                        }
                        if (fEnd <= guardLastEnd || fEnd >= docEnd - 1) break;
                        guardLastEnd = fEnd;
                        fr.SetRange(fEnd, docEnd);
                    }
                }
                catch { }
            }
            return matched;
        }

        private void RenumberDocumentHeadingsInternal(dynamic doc)
        {
            List<FoundParagraphInfo> found = FindExplicitHeadingsFast(doc);
            if (found.Count == 0) return;

            List<dynamic> headingParas = new List<dynamic>();
            List<KeyValuePair<int, string>> entries = new List<KeyValuePair<int, string>>();
            for (int i = 0; i < found.Count; i++)
            {
                headingParas.Add(found[i].Paragraph);
                entries.Add(new KeyValuePair<int, string>(found[i].Level, found[i].Text));
            }
            ApplyRenumberedEntries(doc, headingParas, entries);
        }

        private void ApplyRenumberedEntries(dynamic doc, List<dynamic> headingParas, List<KeyValuePair<int, string>> entries)
        {
            List<string> updated = ChineseTypography.ComputeRenumberedHeadings(entries);
            for (int i = 0; i < headingParas.Count; i++)
            {
                try
                {
                    dynamic p = headingParas[i];
                    dynamic r = p.Range;
                    string curText = (Convert.ToString(r.Text) ?? "").Replace("\r", "").Trim();
                    if (curText != updated[i])
                    {
                        int endPos = Convert.ToInt32(r.End) - 1;
                        int startPos = Convert.ToInt32(r.Start);
                        if (endPos >= startPos)
                        {
                            doc.Range(startPos, endPos).Text = updated[i];
                        }
                    }
                }
                catch { }
            }
        }

        public void SetSelectedParagraphAsHeading(int level, DocumentTemplate activeTpl, bool preserveFormat, bool track)
        {
            ExecuteUndoable(level == 0 ? "设为正文" : ("设为标题 " + level), track, true, delegate(dynamic doc)
            {
                DocumentTemplate tpl = activeTpl ?? TemplateParser.GetBuiltInTemplates()[0];
                foreach (dynamic p in _app.Selection.Paragraphs)
                {
                    ApplyHeadingLevelToParagraph(doc, p, level, tpl, preserveFormat);
                }
                RenumberDocumentHeadingsInternal(doc);
            });
        }

        public void SetParagraphAsHeadingByRangeStart(int rangeStart, int level, DocumentTemplate activeTpl, bool preserveFormat, bool track)
        {
            ExecuteUndoable(level == 0 ? "改为正文" : ("改为标题 " + level), track, true, delegate(dynamic doc)
            {
                dynamic p = GetParagraphAtRangeStart(doc, rangeStart);
                DocumentTemplate tpl = activeTpl ?? TemplateParser.GetBuiltInTemplates()[0];
                ApplyHeadingLevelToParagraph(doc, p, level, tpl, preserveFormat);
                RenumberDocumentHeadingsInternal(doc);
            });
        }

        public void SetParagraphAsHeadingByIndex(int paragraphIndex, int level, DocumentTemplate activeTpl, bool preserveFormat, bool track)
        {
            ExecuteUndoable(level == 0 ? "改为正文" : ("改为标题 " + level), track, true, delegate(dynamic doc)
            {
                if (paragraphIndex < 1 || paragraphIndex > (int)doc.Paragraphs.Count) return;
                DocumentTemplate tpl = activeTpl ?? TemplateParser.GetBuiltInTemplates()[0];
                ApplyHeadingLevelToParagraph(doc, doc.Paragraphs[paragraphIndex], level, tpl, preserveFormat);
                RenumberDocumentHeadingsInternal(doc);
            });
        }

        private void ApplyHeadingLevelToParagraph(dynamic doc, dynamic p, int level, DocumentTemplate activeTpl, bool preserveFormat)
        {
            dynamic r = p.Range;
            string raw = (Convert.ToString(r.Text) ?? "").Replace("\r", "").Trim();
            if (level == 0)
            {
                string stripped = ChineseTypography.StripHeadingPrefix(raw);
                if (stripped.Length > 0 && stripped != raw)
                {
                    doc.Range(Convert.ToInt32(r.Start), Convert.ToInt32(r.End) - 1).Text = stripped;
                }
                if (preserveFormat)
                {
                    p.OutlineLevel = 10; // wdOutlineLevelBodyText
                    return;
                }
                DocumentTemplate bodyTpl = activeTpl ?? TemplateParser.GetBuiltInTemplates()[0];
                p.Style = doc.Styles[WdStyleNormal];
                ApplyStyleSpecToRange(p.Range, bodyTpl.Body);
                return;
            }

            if (preserveFormat)
            {
                p.OutlineLevel = (level >= 1 && level <= 3) ? level : 10;
                return;
            }

            DocumentTemplate tpl = activeTpl ?? TemplateParser.GetBuiltInTemplates()[0];
            if (level == 1)
            {
                p.Style = doc.Styles[WdStyleHeading1];
                ApplyStyleSpecToRange(p.Range, tpl.Heading1);
            }
            else if (level == 2)
            {
                p.Style = doc.Styles[WdStyleHeading2];
                ApplyStyleSpecToRange(p.Range, tpl.Heading2);
            }
            else
            {
                p.Style = doc.Styles[WdStyleHeading3];
                ApplyStyleSpecToRange(p.Range, tpl.Heading3);
            }
        }

        public int RenumberAllHeadings(bool track)
        {
            int count = 0;
            ExecuteUndoable("重排全文标题编号", track, true, delegate(dynamic doc)
            {
                int totalNonEmpty;
                List<string> lines = ExtractCleanNonTableLines(doc, out totalNonEmpty);
                List<KeyValuePair<int, string>> candidates = new List<KeyValuePair<int, string>>();
                for (int i = 0; i < lines.Count; i++)
                {
                    string line = lines[i];
                    if (line.Length > 100) continue;
                    int detected = ChineseTypography.DetectHeadingLevel(line);
                    if (detected > 0)
                    {
                        candidates.Add(new KeyValuePair<int, string>(detected >= 3 ? 3 : detected, line));
                    }
                }

                List<FoundParagraphInfo> fakeFound = LocateCandidateLinesFast(doc, candidates);
                for (int i = 0; i < fakeFound.Count; i++)
                {
                    try
                    {
                        dynamic p = fakeFound[i].Paragraph;
                        if (GetExplicitHeadingLevel(p) == 0)
                        {
                            int lvl = fakeFound[i].Level;
                            if (lvl == 1) p.Style = doc.Styles[WdStyleHeading1];
                            else if (lvl == 2) p.Style = doc.Styles[WdStyleHeading2];
                            else p.Style = doc.Styles[WdStyleHeading3];
                        }
                    }
                    catch { }
                }

                List<FoundParagraphInfo> allHeadings = FindExplicitHeadingsFast(doc);
                List<dynamic> headingParas = new List<dynamic>();
                List<KeyValuePair<int, string>> entries = new List<KeyValuePair<int, string>>();
                for (int i = 0; i < allHeadings.Count; i++)
                {
                    headingParas.Add(allHeadings[i].Paragraph);
                    entries.Add(new KeyValuePair<int, string>(allHeadings[i].Level, allHeadings[i].Text));
                }
                ApplyRenumberedEntries(doc, headingParas, entries);
                count = allHeadings.Count;
            });
            return count;
        }

        public List<NavOutlineItem> ScanDocumentOutline()
        {
            List<NavOutlineItem> items = new List<NavOutlineItem>();
            if (!HasActiveDocument()) return items;
            dynamic doc = _app.ActiveDocument;

            Dictionary<int, NavOutlineItem> byStart = new Dictionary<int, NavOutlineItem>();
            List<FoundParagraphInfo> explicitHeadings = FindExplicitHeadingsFast(doc);
            for (int i = 0; i < explicitHeadings.Count && byStart.Count < 500; i++)
            {
                FoundParagraphInfo h = explicitHeadings[i];
                NavOutlineItem hi = new NavOutlineItem();
                hi.ParagraphIndex = i + 1;
                hi.RangeStart = h.RangeStart;
                hi.Kind = "h" + h.Level;
                hi.Level = h.Level;
                hi.DisplayText = h.Text;
                hi.StyleName = "标题 " + h.Level;
                byStart[h.RangeStart] = hi;
            }

            int totalNonEmpty;
            List<string> lines = ExtractCleanNonTableLines(doc, out totalNonEmpty);
            List<KeyValuePair<int, string>> candidates = new List<KeyValuePair<int, string>>();
            bool firstTitleCandidateAdded = false;

            for (int i = 0; i < lines.Count && candidates.Count < 500; i++)
            {
                string t = lines[i];
                if (!firstTitleCandidateAdded && i < 5 && t.Length <= 80 && !t.EndsWith("。"))
                {
                    firstTitleCandidateAdded = true;
                    candidates.Add(new KeyValuePair<int, string>(0, t));
                    continue;
                }
                if (t.Length > 100) continue;
                if (t[0] == '图' && Regex.IsMatch(t, FigLeadPattern))
                {
                    candidates.Add(new KeyValuePair<int, string>(101, t));
                    continue;
                }
                if (t[0] == '表' && Regex.IsMatch(t, TblLeadPattern))
                {
                    candidates.Add(new KeyValuePair<int, string>(102, t));
                    continue;
                }
                int lvl = ChineseTypography.DetectHeadingLevel(t);
                if (lvl > 0)
                {
                    candidates.Add(new KeyValuePair<int, string>(lvl >= 3 ? 3 : lvl, t));
                }
            }

            List<FoundParagraphInfo> foundCands = LocateCandidateLinesFast(doc, candidates);
            for (int i = 0; i < foundCands.Count; i++)
            {
                FoundParagraphInfo fc = foundCands[i];
                if (byStart.ContainsKey(fc.RangeStart)) continue; // explicit headings take priority
                if (byStart.Count >= 500) break;
                NavOutlineItem ni = new NavOutlineItem();
                ni.ParagraphIndex = i + 1;
                ni.RangeStart = fc.RangeStart;
                ni.DisplayText = fc.Text;
                if (fc.Level == 0)
                {
                    ni.Kind = "title";
                    ni.Level = 0;
                    ni.StyleName = "标题";
                }
                else if (fc.Level == 101)
                {
                    ni.Kind = "figure";
                    ni.Level = 0;
                    ni.StyleName = "图题";
                }
                else if (fc.Level == 102)
                {
                    ni.Kind = "table";
                    ni.Level = 0;
                    ni.StyleName = "表题";
                }
                else
                {
                    ni.Kind = "h" + fc.Level;
                    ni.Level = fc.Level;
                    ni.StyleName = "标题 " + fc.Level;
                }
                byStart[fc.RangeStart] = ni;
            }

            items.AddRange(byStart.Values);
            items.Sort(delegate(NavOutlineItem a, NavOutlineItem b)
            {
                return a.RangeStart.CompareTo(b.RangeStart);
            });
            if (items.Count > 500) items.RemoveRange(500, items.Count - 500);
            return items;
        }

        public int ApplyStyleToRangeStart(int rangeStart, StyleRuleSpec spec, bool applyToSameKind, bool track)
        {
            int count = 0;
            ExecuteUndoable(applyToSameKind ? "批量修改同级格式" : "修改选中部分格式", track, applyToSameKind, delegate(dynamic doc)
            {
                dynamic targetPara = GetParagraphAtRangeStart(doc, rangeStart);
                dynamic targetRange = targetPara.Range;
                if (!applyToSameKind)
                {
                    ApplyStyleSpecToRange(targetRange, spec);
                    count = 1;
                    return;
                }

                string targetText = (Convert.ToString(targetRange.Text) ?? "").Replace("\r", "").Trim();
                int targetLvl = GetHeadingLevelFromParagraph(targetPara, targetText);
                bool targetIsFig = Regex.IsMatch(targetText, FigLeadPattern);
                bool targetIsTbl = Regex.IsMatch(targetText, TblLeadPattern);
                int targetStart = Convert.ToInt32(targetRange.Start);

                foreach (dynamic p in doc.Paragraphs)
                {
                    try
                    {
                        int ol = 10;
                        try { ol = Convert.ToInt32(p.OutlineLevel); } catch { }
                        dynamic r = p.Range;
                        string rawText = Convert.ToString(r.Text) ?? "";
                        if (rawText.Length == 0 || rawText.IndexOf('\a') >= 0) continue;
                        if ((targetLvl > 0 || targetIsFig || targetIsTbl) && ol == 10 && rawText.Length > 100) continue;
                        if (IsRangeInTableFast(r)) continue;

                        string t = rawText.Replace("\r", "").Trim();
                        if (t.Length == 0) continue;
                        bool match = false;
                        if (targetIsFig && t[0] == '图' && Regex.IsMatch(t, FigLeadPattern)) match = true;
                        else if (targetIsTbl && t[0] == '表' && Regex.IsMatch(t, TblLeadPattern)) match = true;
                        else if (targetLvl > 0 && GetHeadingLevelFromParagraph(p, t) == targetLvl) match = true;
                        else if (Convert.ToInt32(r.Start) == targetStart) match = true;

                        if (match)
                        {
                            ApplyStyleSpecToRange(r, spec);
                            count++;
                        }
                    }
                    catch { }
                }
            });
            return count;
        }

        public int ApplyStyleToParagraphIndex(int paragraphIndex, StyleRuleSpec spec, bool applyToSameKind, bool track)
        {
            if (!HasActiveDocument()) return 0;
            dynamic doc = _app.ActiveDocument;
            if (paragraphIndex < 1 || paragraphIndex > (int)doc.Paragraphs.Count) return 0;
            int rs = Convert.ToInt32(doc.Paragraphs[paragraphIndex].Range.Start);
            return ApplyStyleToRangeStart(rs, spec, applyToSameKind, track);
        }

        public void ApplyStyleRuleToSelection(StyleRuleSpec spec, bool track)
        {
            ExecuteUndoable("套用段落格式", track, delegate(dynamic doc)
            {
                ApplyStyleSpecToRange(_app.Selection.Paragraphs.Count > 0 ? _app.Selection.Range : _app.Selection, spec);
            });
        }

        public CustomQuickStyle CaptureSelectionAsStyle(string name)
        {
            if (!HasActiveDocument()) throw new InvalidOperationException("当前没有打开的 Word 文档。");
            dynamic sel = _app.Selection;
            StyleRuleSpec spec = new StyleRuleSpec();
            try
            {
                dynamic f = sel.Font;
                string ea = Convert.ToString(f.NameFarEast);
                string asc = Convert.ToString(f.NameAscii);
                if (!string.IsNullOrEmpty(ea)) spec.FontEastAsia = ea;
                if (!string.IsNullOrEmpty(asc)) spec.FontAscii = asc;
                double sz = SafeDouble(delegate { return Convert.ToDouble(f.Size); }, 12.0);
                if (sz > 0 && sz < 400) spec.FontSizePt = sz;
                try { spec.Bold = Convert.ToInt32(f.Bold) == -1; } catch { }
                try { spec.Italic = Convert.ToInt32(f.Italic) == -1; } catch { }
            }
            catch { }

            try
            {
                dynamic pf = sel.ParagraphFormat;
                spec.Alignment = Convert.ToInt32(pf.Alignment);
                spec.SpaceBeforePt = SafeDouble(delegate { return Convert.ToDouble(pf.SpaceBefore); }, 0);
                spec.SpaceAfterPt = SafeDouble(delegate { return Convert.ToDouble(pf.SpaceAfter); }, 0);
                int rule = Convert.ToInt32(pf.LineSpacingRule);
                double ls = SafeDouble(delegate { return Convert.ToDouble(pf.LineSpacing); }, 18);
                if (rule == WdLineSpaceExactly)
                {
                    spec.LineSpacingRule = "exact";
                    spec.LineSpacingValue = ls;
                }
                else
                {
                    spec.LineSpacingRule = "multiple";
                    spec.LineSpacingValue = Math.Round(ls / 12.0, 2);
                }
                double fl = SafeDouble(delegate { return Convert.ToDouble(pf.CharacterUnitFirstLineIndent); }, 0);
                if (fl < 0) spec.HangingChars = -fl;
                else spec.FirstLineChars = fl;
            }
            catch { }

            CustomQuickStyle style = new CustomQuickStyle();
            style.Name = string.IsNullOrEmpty(name) ? "自定义样式" : name;
            style.Spec = spec;
            return style;
        }

        public int SyncSelectedHeadingToAllSameLevel(bool track)
        {
            int updated = 0;
            ExecuteUndoable("同步同级标题格式", track, true, delegate(dynamic doc)
            {
                dynamic curPara = _app.Selection.Paragraphs[1];
                string curText = (Convert.ToString(curPara.Range.Text) ?? "").Trim();
                int targetLevel = GetHeadingLevelFromParagraph(curPara, curText);
                string curStyle = "";
                try { curStyle = Convert.ToString(curPara.Style.NameLocal); } catch { }

                StyleRuleSpec captured = CaptureSelectionAsStyle("temp").Spec;
                foreach (dynamic p in doc.Paragraphs)
                {
                    try
                    {
                        dynamic r = p.Range;
                        string rawText = Convert.ToString(r.Text) ?? "";
                        if (rawText.Length == 0 || rawText.Length > 100 || rawText.IndexOf('\a') >= 0) continue;
                        if (IsRangeInTableFast(r)) continue;
                        string t = rawText.Replace("\r", "").Trim();
                        if (t.Length == 0) continue;
                        string st = "";
                        try { st = Convert.ToString(p.Style.NameLocal); } catch { }
                        bool match = false;
                        if (targetLevel > 0 && GetHeadingLevelFromParagraph(p, t) == targetLevel) match = true;
                        else if (curStyle.Length > 0 && curStyle != "正文" && curStyle != "Normal" && st == curStyle) match = true;

                        if (match)
                        {
                            ApplyStyleSpecToRange(r, captured);
                            updated++;
                        }
                    }
                    catch { }
                }
            });
            return updated;
        }

        public DocumentTemplate ExtractTemplateFromActiveDoc()
        {
            if (!HasActiveDocument()) throw new InvalidOperationException("当前没有打开的 Word 文档。");
            dynamic doc = _app.ActiveDocument;
            DocumentTemplate tpl = new DocumentTemplate();
            tpl.Name = Path.GetFileNameWithoutExtension(Convert.ToString(doc.Name)) + "（提取）";
            tpl.Source = "active_doc";
            tpl.Description = "从当前活动文档提取的页面边距与样式规范。";

            try
            {
                dynamic ps = doc.PageSetup;
                tpl.TopMarginCm = Math.Round(PtToCm(Convert.ToDouble(ps.TopMargin)), 2);
                tpl.BottomMarginCm = Math.Round(PtToCm(Convert.ToDouble(ps.BottomMargin)), 2);
                tpl.LeftMarginCm = Math.Round(PtToCm(Convert.ToDouble(ps.LeftMargin)), 2);
                tpl.RightMarginCm = Math.Round(PtToCm(Convert.ToDouble(ps.RightMargin)), 2);
                tpl.HeaderDistCm = Math.Round(PtToCm(Convert.ToDouble(ps.HeaderDistance)), 2);
                tpl.FooterDistCm = Math.Round(PtToCm(Convert.ToDouble(ps.FooterDistance)), 2);
            }
            catch { }

            tpl.Body = ReadBuiltinStyle(doc, WdStyleNormal, TemplateParser.GetBuiltInTemplates()[0].Body);
            tpl.Title = ReadBuiltinStyle(doc, WdStyleTitle, TemplateParser.GetBuiltInTemplates()[0].Title);
            tpl.Heading1 = ReadBuiltinStyle(doc, WdStyleHeading1, TemplateParser.GetBuiltInTemplates()[0].Heading1);
            tpl.Heading2 = ReadBuiltinStyle(doc, WdStyleHeading2, TemplateParser.GetBuiltInTemplates()[0].Heading2);
            tpl.Heading3 = ReadBuiltinStyle(doc, WdStyleHeading3, TemplateParser.GetBuiltInTemplates()[0].Heading3);
            return tpl;
        }

        private StyleRuleSpec ReadBuiltinStyle(dynamic doc, int styleConst, StyleRuleSpec fallback)
        {
            try
            {
                dynamic st = doc.Styles[styleConst];
                StyleRuleSpec s = new StyleRuleSpec();
                string ea = Convert.ToString(st.Font.NameFarEast);
                string asc = Convert.ToString(st.Font.NameAscii);
                s.FontEastAsia = string.IsNullOrEmpty(ea) ? fallback.FontEastAsia : ea;
                s.FontAscii = string.IsNullOrEmpty(asc) ? fallback.FontAscii : asc;
                double fSz = SafeDouble(delegate { return Convert.ToDouble(st.Font.Size); }, fallback.FontSizePt);
                s.FontSizePt = (fSz > 0 && fSz < 400) ? fSz : fallback.FontSizePt;
                s.Bold = Convert.ToInt32(st.Font.Bold) == -1;
                int align = Convert.ToInt32(st.ParagraphFormat.Alignment);
                s.Alignment = (align >= 0 && align <= 4) ? align : fallback.Alignment;

                double sb = SafeDouble(delegate { return Convert.ToDouble(st.ParagraphFormat.SpaceBefore); }, 0);
                if (sb < 0 || sb > 1000) sb = 0;
                if (sb < 0.05)
                {
                    double lub = SafeDouble(delegate { return Convert.ToDouble(st.ParagraphFormat.LineUnitBefore); }, 0);
                    if (lub > 0 && lub < 100) sb = Math.Round(lub * Math.Max(10.5, s.FontSizePt), 1);
                }
                s.SpaceBeforePt = Math.Round(sb, 1);

                double sa = SafeDouble(delegate { return Convert.ToDouble(st.ParagraphFormat.SpaceAfter); }, 0);
                if (sa < 0 || sa > 1000) sa = 0;
                if (sa < 0.05)
                {
                    double lua = SafeDouble(delegate { return Convert.ToDouble(st.ParagraphFormat.LineUnitAfter); }, 0);
                    if (lua > 0 && lua < 100) sa = Math.Round(lua * Math.Max(10.5, s.FontSizePt), 1);
                }
                s.SpaceAfterPt = Math.Round(sa, 1);

                int rule = Convert.ToInt32(st.ParagraphFormat.LineSpacingRule);
                double ls = SafeDouble(delegate { return Convert.ToDouble(st.ParagraphFormat.LineSpacing); }, 18);
                if (rule == WdLineSpaceExactly) { s.LineSpacingRule = "exact"; s.LineSpacingValue = ls; }
                else { s.LineSpacingRule = "multiple"; s.LineSpacingValue = Math.Round(Math.Max(0.5, ls / 12.0), 2); }
                double fl = SafeDouble(delegate { return Convert.ToDouble(st.ParagraphFormat.CharacterUnitFirstLineIndent); }, fallback.FirstLineChars);
                if (fl < -20 || fl > 20) fl = fallback.FirstLineChars;
                if (fl < 0) s.HangingChars = -fl; else s.FirstLineChars = fl;
                return s;
            }
            catch
            {
                return fallback;
            }
        }

        public StyleRuleSpec ReadParagraphStyleAtRangeStart(int rangeStart)
        {
            StyleRuleSpec s = new StyleRuleSpec();
            if (!HasActiveDocument()) return s;
            try
            {
                dynamic doc = _app.ActiveDocument;
                dynamic r = GetParagraphAtRangeStart(doc, rangeStart).Range;
                try
                {
                    string ea = Convert.ToString(r.Font.NameFarEast);
                    string asc = Convert.ToString(r.Font.NameAscii);
                    if (!string.IsNullOrEmpty(ea)) s.FontEastAsia = ea;
                    if (!string.IsNullOrEmpty(asc)) s.FontAscii = asc;
                    double fSz = SafeDouble(delegate { return Convert.ToDouble(r.Font.Size); }, 12.0);
                    if (fSz > 0 && fSz < 400) s.FontSizePt = fSz;
                    try { s.Bold = Convert.ToInt32(r.Font.Bold) == -1; } catch { }
                }
                catch { }
                try
                {
                    dynamic pf = r.ParagraphFormat;
                    int al = Convert.ToInt32(pf.Alignment);
                    if (al >= 0 && al <= 4) s.Alignment = al;
                    double sb = SafeDouble(delegate { return Convert.ToDouble(pf.SpaceBefore); }, 0);
                    if (sb < 0 || sb > 1000) sb = 0;
                    if (sb < 0.05)
                    {
                        double lub = SafeDouble(delegate { return Convert.ToDouble(pf.LineUnitBefore); }, 0);
                        if (lub > 0 && lub < 100) sb = Math.Round(lub * Math.Max(10.5, s.FontSizePt), 1);
                    }
                    s.SpaceBeforePt = Math.Round(sb, 1);
                    double sa = SafeDouble(delegate { return Convert.ToDouble(pf.SpaceAfter); }, 0);
                    if (sa < 0 || sa > 1000) sa = 0;
                    if (sa < 0.05)
                    {
                        double lua = SafeDouble(delegate { return Convert.ToDouble(pf.LineUnitAfter); }, 0);
                        if (lua > 0 && lua < 100) sa = Math.Round(lua * Math.Max(10.5, s.FontSizePt), 1);
                    }
                    s.SpaceAfterPt = Math.Round(sa, 1);
                    double fl = SafeDouble(delegate { return Convert.ToDouble(pf.CharacterUnitFirstLineIndent); }, 0);
                    if (fl >= 0 && fl < 20) s.FirstLineChars = Math.Round(fl, 1);
                    int rule = Convert.ToInt32(pf.LineSpacingRule);
                    double ls = SafeDouble(delegate { return Convert.ToDouble(pf.LineSpacing); }, 18);
                    if (rule == WdLineSpaceExactly) { s.LineSpacingRule = "exact"; s.LineSpacingValue = ls; }
                    else { s.LineSpacingRule = "multiple"; s.LineSpacingValue = Math.Round(Math.Max(0.5, ls / 12.0), 2); }
                }
                catch { }
            }
            catch { }
            return s;
        }

        public string ApplyTemplateToActiveDoc(DocumentTemplate tpl, bool track)
        {
            int titleCount = 0;
            int headingCount = 0;
            int bodyCount = 0;
            int tableCount = 0;

            ExecuteUndoable("应用模板 " + tpl.Name, track, true, delegate(dynamic doc)
            {
                // Sync Word built-in styles with the active template so Heading 1/2/3 never revert to default blue 等线
                SyncBuiltinStyle(doc, WdStyleNormal, tpl.Body);
                SyncBuiltinStyle(doc, WdStyleTitle, tpl.Title);
                SyncBuiltinStyle(doc, WdStyleHeading1, tpl.Heading1);
                SyncBuiltinStyle(doc, WdStyleHeading2, tpl.Heading2);
                SyncBuiltinStyle(doc, WdStyleHeading3, tpl.Heading3);

                // Apply page margins
                dynamic ps = doc.PageSetup;
                ps.TopMargin = (float)CmToPt(tpl.TopMarginCm);
                ps.BottomMargin = (float)CmToPt(tpl.BottomMarginCm);
                ps.LeftMargin = (float)CmToPt(tpl.LeftMarginCm);
                ps.RightMargin = (float)CmToPt(tpl.RightMarginCm);
                ps.HeaderDistance = (float)CmToPt(tpl.HeaderDistCm);
                ps.FooterDistance = (float)CmToPt(tpl.FooterDistCm);

                // Apply body style once in bulk to avoid 17xN COM calls on large documents
                ApplyStyleSpecToRange(doc.Content, tpl.Body);

                // Extract non-table text lines in ONE COM call and locate only title/heading ranges via native C++ Find
                int totalNonEmptyLines;
                List<string> lines = ExtractCleanNonTableLines(doc, out totalNonEmptyLines);
                List<KeyValuePair<int, string>> candidates = new List<KeyValuePair<int, string>>();
                for (int i = 0; i < lines.Count; i++)
                {
                    string t = lines[i];
                    if (i == 0)
                    {
                        candidates.Add(new KeyValuePair<int, string>(0, t));
                        continue;
                    }
                    if (t.Length > 100) continue;
                    int lvl = ChineseTypography.DetectHeadingLevel(t);
                    if (lvl > 0)
                    {
                        candidates.Add(new KeyValuePair<int, string>(lvl >= 3 ? 3 : lvl, t));
                    }
                }

                HashSet<int> appliedStarts = new HashSet<int>();
                List<FoundParagraphInfo> found = LocateCandidateLinesFast(doc, candidates);
                for (int i = 0; i < found.Count; i++)
                {
                    FoundParagraphInfo item = found[i];
                    try
                    {
                        if (item.Level == 0) { ApplyStyleSpecToRange(item.Range, tpl.Title); titleCount++; }
                        else if (item.Level == 1) { ApplyStyleSpecToRange(item.Range, tpl.Heading1); headingCount++; }
                        else if (item.Level == 2) { ApplyStyleSpecToRange(item.Range, tpl.Heading2); headingCount++; }
                        else { ApplyStyleSpecToRange(item.Range, tpl.Heading3); headingCount++; }
                        appliedStarts.Add(item.RangeStart);
                    }
                    catch { }
                }

                // Also style any already-explicit Heading 1/2/3 paragraphs that don't match numeric patterns
                List<FoundParagraphInfo> explicitHeadings = FindExplicitHeadingsFast(doc);
                for (int i = 0; i < explicitHeadings.Count; i++)
                {
                    FoundParagraphInfo h = explicitHeadings[i];
                    if (appliedStarts.Contains(h.RangeStart)) continue;
                    try
                    {
                        if (h.Level == 1) ApplyStyleSpecToRange(h.Range, tpl.Heading1);
                        else if (h.Level == 2) ApplyStyleSpecToRange(h.Range, tpl.Heading2);
                        else ApplyStyleSpecToRange(h.Range, tpl.Heading3);
                        headingCount++;
                        appliedStarts.Add(h.RangeStart);
                    }
                    catch { }
                }

                bodyCount = Math.Max(0, totalNonEmptyLines - titleCount - headingCount);

                // Format inline images once (clear body indent & center)
                foreach (dynamic shape in doc.InlineShapes)
                {
                    try
                    {
                        dynamic imgPf = shape.Range.ParagraphFormat;
                        imgPf.CharacterUnitFirstLineIndent = 0f;
                        imgPf.FirstLineIndent = 0f;
                        imgPf.Alignment = WdAlignCenter;
                    }
                    catch { }
                }

                foreach (dynamic tbl in doc.Tables)
                {
                    try
                    {
                        if (IsEquationLayoutTable(tbl) || IsCoverInfoTable(tbl)) continue;
                        if (tpl.ThreeLineTables)
                        {
                            StyleTableAsThreeLine(tbl);
                            tableCount++;
                        }
                        else
                        {
                            tbl.Range.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                            tbl.Range.ParagraphFormat.FirstLineIndent = 0f;
                        }
                    }
                    catch { }
                }
            });

            return string.Format("已套用「{0}」：主标题 {1}、各级标题 {2}、正文 {3} 段、三线表 {4} 张。",
                tpl.Name, titleCount, headingCount, bodyCount, tableCount);
        }

        private void StyleTableAsThreeLine(dynamic tbl)
        {
            StyleTableAsThreeLine(tbl, 0.85, 0.65, WdAlignCenter);
        }

        private void StyleTableAsThreeLine(dynamic tbl, double headerHeightCm, double dataHeightCm)
        {
            StyleTableAsThreeLine(tbl, headerHeightCm, dataHeightCm, WdAlignCenter);
        }

        private void ApplyTableHeaderAlignmentInternal(dynamic tbl, int headerAlign)
        {
            try
            {
                tbl.Rows[1].Range.ParagraphFormat.Alignment = headerAlign;
            }
            catch
            {
                // Fallback for tables with vertically merged row-1 cells
                try
                {
                    foreach (dynamic cell in tbl.Range.Cells)
                    {
                        try
                        {
                            if (Convert.ToInt32(cell.RowIndex) == 1)
                            {
                                cell.Range.ParagraphFormat.Alignment = headerAlign;
                            }
                        }
                        catch { }
                    }
                }
                catch { }
            }
        }

        private void StyleTableAsThreeLine(dynamic tbl, double headerHeightCm, double dataHeightCm, int headerAlign)
        {
            tbl.Borders.Enable = 0;
            dynamic bTop = tbl.Borders[WdBorderTop];
            bTop.LineStyle = WdLineStyleSingle;
            bTop.LineWidth = WdLineWidth150pt;
            dynamic bBot = tbl.Borders[WdBorderBottom];
            bBot.LineStyle = WdLineStyleSingle;
            bBot.LineWidth = WdLineWidth150pt;
            tbl.Borders[WdBorderLeft].LineStyle = WdLineStyleNone;
            tbl.Borders[WdBorderRight].LineStyle = WdLineStyleNone;
            tbl.Borders[WdBorderHorizontal].LineStyle = WdLineStyleNone;
            tbl.Borders[WdBorderVertical].LineStyle = WdLineStyleNone;

            // Font & alignment across table
            dynamic rng = tbl.Range;
            rng.Font.NameFarEast = "宋体";
            rng.Font.NameAscii = "Times New Roman";
            rng.Font.NameOther = "Times New Roman";
            rng.Font.Size = 10.5f; // 五号
            rng.Font.Bold = 0;
            rng.ParagraphFormat.LeftIndent = 0f;
            rng.ParagraphFormat.RightIndent = 0f;
            rng.ParagraphFormat.CharacterUnitLeftIndent = 0f;
            rng.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
            rng.ParagraphFormat.FirstLineIndent = 0f;
            rng.ParagraphFormat.Alignment = WdAlignCenter;
            rng.ParagraphFormat.SpaceBefore = 2f;
            rng.ParagraphFormat.SpaceAfter = 2f;
            rng.ParagraphFormat.LineSpacingRule = WdLineSpaceSingle;

            try
            {
                dynamic headerRow = tbl.Rows[1];
                dynamic hBot = headerRow.Borders[WdBorderBottom];
                hBot.LineStyle = WdLineStyleSingle;
                hBot.LineWidth = WdLineWidth075pt;
                try { headerRow.HeadingFormat = -1; } catch { }
                try { headerRow.Range.Font.Bold = -1; } catch { }
            }
            catch { }

            ApplyTableHeaderAlignmentInternal(tbl, headerAlign);
            ApplyRowHeightsInternal(tbl, headerHeightCm, dataHeightCm, false);
            try { tbl.Rows.Alignment = WdAlignCenter; } catch { }
            try { tbl.Range.Cells.VerticalAlignment = WdCellAlignVerticalCenter; } catch { }
            try { tbl.AutoFitBehavior(2); } catch { } // wdAutoFitWindow
        }

        private void ApplyRowHeightsInternal(dynamic tbl, double headerHeightCm, double dataHeightCm, bool exactRule)
        {
            int rowRule = exactRule ? 2 : 1; // wdRowHeightExactly=2, wdRowHeightAtLeast=1
            float hPt = (float)CmToPt(Math.Max(0.35, headerHeightCm));
            float dPt = (float)CmToPt(Math.Max(0.35, dataHeightCm));
            try
            {
                bool first = true;
                foreach (dynamic row in tbl.Rows)
                {
                    row.HeightRule = rowRule;
                    row.Height = first ? hPt : dPt;
                    first = false;
                }
            }
            catch
            {
                // Fallback for tables with vertically merged cells (cannot access individual tbl.Rows)
                try
                {
                    tbl.Range.Rows.HeightRule = rowRule;
                    tbl.Range.Rows.Height = dPt;
                }
                catch { }
            }
        }

        public void SetCurrentTableRowHeights(double headerHeightCm, double dataHeightCm, bool exactRule, bool track)
        {
            ExecuteUndoable("调整三线表行高", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                if (!(bool)sel.Information(WdWithInTable))
                {
                    throw new InvalidOperationException("请先将光标放入表格中。");
                }
                ApplyRowHeightsInternal(sel.Tables[1], headerHeightCm, dataHeightCm, exactRule);
            });
        }

        public void SetCurrentTableHeaderAlignment(int alignment, bool track)
        {
            ExecuteUndoable("设置表头对齐", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                if (!IsRangeInTableFast(sel.Range))
                {
                    throw new InvalidOperationException("请先将光标放入表格中。");
                }
                ApplyTableHeaderAlignmentInternal(sel.Tables[1], alignment);
            });
        }

        public void ConvertCurrentTableToThreeLine(bool track)
        {
            ConvertCurrentTableToThreeLine(WdAlignCenter, track);
        }

        public void ConvertCurrentTableToThreeLine(int headerAlign, bool track)
        {
            ExecuteUndoable("转为学术三线表", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                if (!(bool)sel.Information(WdWithInTable))
                {
                    throw new InvalidOperationException("请先将光标放入需要转换的表格中。");
                }
                StyleTableAsThreeLine(sel.Tables[1], 0.85, 0.65, headerAlign);
            });
        }

        public void InsertThreeLineTableAtCursor(string caption, string[] headers, List<string[]> rows, bool track)
        {
            InsertThreeLineTableAtCursor(caption, headers, rows, WdAlignCenter, WdAlignCenter, track);
        }

        private void InsertTableCaptionBeforeTable(dynamic doc, dynamic sel, string caption, int captionAlign)
        {
            sel.Collapse(WdCollapseEnd);
            // If current paragraph is non-empty, move to its end and start a fresh paragraph
            try
            {
                dynamic curPara = sel.Paragraphs[1].Range;
                string curTxt = (Convert.ToString(curPara.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                if (curTxt.Length > 0)
                {
                    int pEnd = Convert.ToInt32(curPara.End) - 1;
                    if (pEnd >= 0)
                    {
                        dynamic br = doc.Range(pEnd, pEnd);
                        br.InsertParagraphAfter();
                        sel.SetRange(pEnd + 1, pEnd + 1);
                    }
                }
            }
            catch { }

            if (!string.IsNullOrEmpty(caption))
            {
                int nextNum = CountExistingCaptions(doc, "表") + 1;
                string capText = Regex.IsMatch(caption.Trim(), TblLeadPattern) ? caption.Trim() : string.Format("表 {0} {1}", nextNum, caption.Trim());
                int capStart = Convert.ToInt32(sel.Start);
                dynamic capRange = doc.Range(capStart, capStart);
                capRange.Text = capText;
                capRange = doc.Range(capStart, capStart + capText.Length);
                capRange.Font.NameFarEast = "黑体";
                capRange.Font.NameAscii = "Times New Roman";
                capRange.Font.NameOther = "Times New Roman";
                capRange.Font.Size = 10.5f;
                capRange.Font.Bold = -1;
                capRange.ParagraphFormat.LeftIndent = 0f;
                capRange.ParagraphFormat.RightIndent = 0f;
                capRange.ParagraphFormat.FirstLineIndent = 0f;
                capRange.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                capRange.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                capRange.ParagraphFormat.Alignment = captionAlign;
                capRange.ParagraphFormat.SpaceBefore = 6f;
                capRange.ParagraphFormat.SpaceAfter = 3f;
                BookmarkCaptionPrefix(doc, capStart, capText, "Tbl");

                // CRITICAL: explicitly advance Selection PAST the caption so the table inserts BELOW it!
                int capEnd = capStart + capText.Length;
                sel.SetRange(capEnd, capEnd);
                sel.TypeParagraph();
            }
        }

        private void MoveCursorToCleanParagraphAfterTable(dynamic doc, dynamic tbl, dynamic sel)
        {
            try
            {
                int afterTbl = Convert.ToInt32(tbl.Range.End);
                int curDocEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                if (afterTbl >= curDocEnd)
                {
                    dynamic br = doc.Range(curDocEnd, curDocEnd);
                    br.InsertParagraphAfter();
                    afterTbl = curDocEnd + 1;
                }
                sel.SetRange(afterTbl, afterTbl);
            }
            catch { }
        }

        public void InsertThreeLineTableAtCursor(string caption, string[] headers, List<string[]> rows, int captionAlign, int headerAlign, bool track)
        {
            ExecuteUndoable("插入学术三线表", track, delegate(dynamic doc)
            {
                int colCount = headers != null && headers.Length > 0 ? headers.Length : (rows != null && rows.Count > 0 ? rows[0].Length : 3);
                int rowCount = 1 + (rows != null ? rows.Count : 0);

                dynamic sel = _app.Selection;
                InsertTableCaptionBeforeTable(doc, sel, caption, captionAlign);

                dynamic tbl = doc.Tables.Add(sel.Range, rowCount, colCount);
                for (int c = 0; c < colCount; c++)
                {
                    string hv = headers != null && c < headers.Length ? headers[c] : ("列 " + (c + 1));
                    tbl.Cell(1, c + 1).Range.Text = hv;
                }
                if (rows != null)
                {
                    for (int r = 0; r < rows.Count; r++)
                    {
                        for (int c = 0; c < colCount; c++)
                        {
                            string cv = c < rows[r].Length ? rows[r][c] : "";
                            tbl.Cell(r + 2, c + 1).Range.Text = cv;
                        }
                    }
                }
                StyleTableAsThreeLine(tbl, 0.85, 0.65, headerAlign);
                MoveCursorToCleanParagraphAfterTable(doc, tbl, sel);
            });
        }

        private static int RgbToWordBgr(int r, int g, int b)
        {
            return r + (g << 8) + (b << 16);
        }

        private static int ResolveShadingColor(string colorKey)
        {
            if (colorKey == "blue_gray") return RgbToWordBgr(0xE8, 0xEE, 0xF7);
            if (colorKey == "light_gray") return RgbToWordBgr(0xEF, 0xEF, 0xEF);
            if (colorKey == "warm_beige") return RgbToWordBgr(0xF5, 0xF0, 0xE6);
            if (colorKey == "mint_green") return RgbToWordBgr(0xE8, 0xF4, 0xEC);
            return WdColorAutomatic;
        }

        private dynamic RequireSelectionInTable()
        {
            dynamic sel = _app.Selection;
            if (!IsRangeInTableFast(sel.Range))
            {
                throw new InvalidOperationException("请先将光标放入表格中。");
            }
            return sel.Tables[1];
        }

        private void ApplyTableBorderPresetInternal(dynamic tbl, string preset)
        {
            if (preset == "none")
            {
                tbl.Borders.Enable = 0;
                return;
            }
            if (preset == "horizontal")
            {
                tbl.Borders.Enable = 0;
                dynamic bTop = tbl.Borders[WdBorderTop];
                bTop.LineStyle = WdLineStyleSingle;
                bTop.LineWidth = WdLineWidth075pt;
                dynamic bBot = tbl.Borders[WdBorderBottom];
                bBot.LineStyle = WdLineStyleSingle;
                bBot.LineWidth = WdLineWidth075pt;
                dynamic bH = tbl.Borders[WdBorderHorizontal];
                bH.LineStyle = WdLineStyleSingle;
                bH.LineWidth = WdLineWidth050pt;
                tbl.Borders[WdBorderLeft].LineStyle = WdLineStyleNone;
                tbl.Borders[WdBorderRight].LineStyle = WdLineStyleNone;
                tbl.Borders[WdBorderVertical].LineStyle = WdLineStyleNone;
                return;
            }
            if (preset == "outer_bold")
            {
                tbl.Borders.Enable = 1;
                int[] outer = new int[] { WdBorderTop, WdBorderBottom, WdBorderLeft, WdBorderRight };
                for (int i = 0; i < outer.Length; i++)
                {
                    dynamic b = tbl.Borders[outer[i]];
                    b.LineStyle = WdLineStyleSingle;
                    b.LineWidth = WdLineWidth150pt;
                }
                int[] inner = new int[] { WdBorderHorizontal, WdBorderVertical };
                for (int i = 0; i < inner.Length; i++)
                {
                    dynamic b = tbl.Borders[inner[i]];
                    b.LineStyle = WdLineStyleSingle;
                    b.LineWidth = WdLineWidth050pt;
                }
                return;
            }

            // Default: "grid"
            tbl.Borders.Enable = 1;
            int[] all = new int[] { WdBorderTop, WdBorderLeft, WdBorderBottom, WdBorderRight, WdBorderHorizontal, WdBorderVertical };
            for (int i = 0; i < all.Length; i++)
            {
                dynamic b = tbl.Borders[all[i]];
                b.LineStyle = WdLineStyleSingle;
                b.LineWidth = WdLineWidth050pt;
            }
        }

        private void StyleTableAsStandardInternal(dynamic tbl, string borderPreset, int headerAlign, bool boldHeader)
        {
            ApplyTableBorderPresetInternal(tbl, borderPreset);

            dynamic rng = tbl.Range;
            rng.Font.NameFarEast = "宋体";
            rng.Font.NameAscii = "Times New Roman";
            rng.Font.NameOther = "Times New Roman";
            rng.Font.Size = 10.5f;
            rng.Font.Bold = 0;
            rng.ParagraphFormat.LeftIndent = 0f;
            rng.ParagraphFormat.RightIndent = 0f;
            rng.ParagraphFormat.CharacterUnitLeftIndent = 0f;
            rng.ParagraphFormat.CharacterUnitRightIndent = 0f;
            rng.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
            rng.ParagraphFormat.FirstLineIndent = 0f;
            rng.ParagraphFormat.Alignment = WdAlignCenter;
            rng.ParagraphFormat.SpaceBefore = 2f;
            rng.ParagraphFormat.SpaceAfter = 2f;
            rng.ParagraphFormat.LineSpacingRule = WdLineSpaceSingle;

            if (boldHeader)
            {
                try
                {
                    dynamic headerRow = tbl.Rows[1];
                    headerRow.HeadingFormat = -1;
                    headerRow.Range.Font.Bold = -1;
                }
                catch
                {
                    try
                    {
                        foreach (dynamic cell in tbl.Range.Cells)
                        {
                            try
                            {
                                if (Convert.ToInt32(cell.RowIndex) == 1)
                                {
                                    cell.Range.Font.Bold = -1;
                                }
                            }
                            catch { }
                        }
                    }
                    catch { }
                }
            }

            ApplyTableHeaderAlignmentInternal(tbl, headerAlign);
            ApplyRowHeightsInternal(tbl, 0.80, 0.65, false);
            try { tbl.Rows.Alignment = WdAlignCenter; } catch { }
            try { tbl.Range.Cells.VerticalAlignment = WdCellAlignVerticalCenter; } catch { }
            try { tbl.AutoFitBehavior(2); } catch { }
        }

        public void InsertBlankStandardTableAtCursor(int rows, int cols, string caption, string borderPreset, int captionAlign, bool track)
        {
            int rCount = Math.Max(1, Math.Min(50, rows));
            int cCount = Math.Max(1, Math.Min(20, cols));
            ExecuteUndoable("插入空白普通表格", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                InsertTableCaptionBeforeTable(doc, sel, caption, captionAlign);

                dynamic tbl = doc.Tables.Add(sel.Range, rCount, cCount);
                StyleTableAsStandardInternal(tbl, borderPreset, WdAlignCenter, false);
                try
                {
                    int afterTbl = Convert.ToInt32(tbl.Range.End);
                    int curDocEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                    if (afterTbl >= curDocEnd)
                    {
                        doc.Range(curDocEnd, curDocEnd).InsertParagraphAfter();
                    }
                }
                catch { }
                try
                {
                    dynamic c1 = tbl.Cell(1, 1).Range;
                    c1.Collapse(WdCollapseStart);
                    sel.SetRange(Convert.ToInt32(c1.Start), Convert.ToInt32(c1.Start));
                }
                catch { }
            });
        }

        public void InsertStandardTableAtCursor(string caption, string[] headers, List<string[]> rows, string borderPreset, int captionAlign, int headerAlign, bool track)
        {
            ExecuteUndoable("插入普通数据表格", track, delegate(dynamic doc)
            {
                int colCount = headers != null && headers.Length > 0 ? headers.Length : (rows != null && rows.Count > 0 ? rows[0].Length : 3);
                int rowCount = 1 + (rows != null ? rows.Count : 0);

                dynamic sel = _app.Selection;
                InsertTableCaptionBeforeTable(doc, sel, caption, captionAlign);

                dynamic tbl = doc.Tables.Add(sel.Range, rowCount, colCount);
                for (int c = 0; c < colCount; c++)
                {
                    string hv = headers != null && c < headers.Length ? headers[c] : ("列 " + (c + 1));
                    tbl.Cell(1, c + 1).Range.Text = hv;
                }
                if (rows != null)
                {
                    for (int r = 0; r < rows.Count; r++)
                    {
                        for (int c = 0; c < colCount; c++)
                        {
                            string cv = c < rows[r].Length ? rows[r][c] : "";
                            tbl.Cell(r + 2, c + 1).Range.Text = cv;
                        }
                    }
                }
                StyleTableAsStandardInternal(tbl, borderPreset, headerAlign, true);
                MoveCursorToCleanParagraphAfterTable(doc, tbl, sel);
            });
        }

        public void ApplyTableBorderPreset(string preset, bool track)
        {
            ExecuteUndoable("设置表格边框", track, delegate(dynamic doc)
            {
                ApplyTableBorderPresetInternal(RequireSelectionInTable(), preset);
            });
        }

        public void EditTableStructure(string op, int splitRows, int splitCols, bool track)
        {
            ExecuteUndoable("编辑表格结构", track, delegate(dynamic doc)
            {
                dynamic tbl = RequireSelectionInTable();
                dynamic sel = _app.Selection;

                if (op == "row_above")
                {
                    sel.Collapse(WdCollapseStart);
                    sel.InsertRowsAbove(1);
                    sel.Collapse(WdCollapseStart);
                }
                else if (op == "row_below")
                {
                    sel.Collapse(WdCollapseStart);
                    sel.InsertRowsBelow(1);
                    sel.Collapse(WdCollapseStart);
                }
                else if (op == "col_left")
                {
                    sel.Collapse(WdCollapseStart);
                    sel.InsertColumns();
                    sel.Collapse(WdCollapseStart);
                }
                else if (op == "col_right")
                {
                    sel.Collapse(WdCollapseStart);
                    sel.InsertColumnsRight();
                    sel.Collapse(WdCollapseStart);
                }
                else if (op == "del_row")
                {
                    if ((int)tbl.Rows.Count <= 1)
                    {
                        throw new InvalidOperationException("表格仅剩 1 行，无法删除。");
                    }
                    int rIdx = 1;
                    int cIdx = 1;
                    try { rIdx = Convert.ToInt32(sel.Cells[1].RowIndex); } catch { }
                    try { cIdx = Convert.ToInt32(sel.Cells[1].ColumnIndex); } catch { }
                    sel.Collapse(WdCollapseStart);
                    try
                    {
                        tbl.Rows[rIdx].Delete();
                    }
                    catch
                    {
                        sel.Rows.Delete();
                    }
                    try
                    {
                        int nr = Math.Max(1, Math.Min(rIdx, Convert.ToInt32(tbl.Rows.Count)));
                        int nc = Math.Max(1, Math.Min(cIdx, Convert.ToInt32(tbl.Columns.Count)));
                        dynamic nextR = tbl.Cell(nr, nc).Range;
                        nextR.Collapse(WdCollapseStart);
                        sel.SetRange(Convert.ToInt32(nextR.Start), Convert.ToInt32(nextR.Start));
                    }
                    catch { }
                }
                else if (op == "del_col")
                {
                    if ((int)tbl.Columns.Count <= 1)
                    {
                        throw new InvalidOperationException("表格仅剩 1 列，无法删除。");
                    }
                    int rIdx = 1;
                    int cIdx = 1;
                    try { rIdx = Convert.ToInt32(sel.Cells[1].RowIndex); } catch { }
                    try { cIdx = Convert.ToInt32(sel.Cells[1].ColumnIndex); } catch { }
                    sel.Collapse(WdCollapseStart);
                    try
                    {
                        tbl.Columns[cIdx].Delete();
                    }
                    catch
                    {
                        sel.Columns.Delete();
                    }
                    try
                    {
                        int nr = Math.Max(1, Math.Min(rIdx, Convert.ToInt32(tbl.Rows.Count)));
                        int nc = Math.Max(1, Math.Min(cIdx, Convert.ToInt32(tbl.Columns.Count)));
                        dynamic nextR = tbl.Cell(nr, nc).Range;
                        nextR.Collapse(WdCollapseStart);
                        sel.SetRange(Convert.ToInt32(nextR.Start), Convert.ToInt32(nextR.Start));
                    }
                    catch { }
                }
                else if (op == "merge")
                {
                    if ((int)sel.Cells.Count < 2)
                    {
                        throw new InvalidOperationException("请先选中至少 2 个相邻单元格再合并。");
                    }
                    sel.Cells.Merge();
                }
                else if (op == "split")
                {
                    int sr = Math.Max(1, Math.Min(10, splitRows));
                    int sc = Math.Max(1, Math.Min(10, splitCols));
                    if ((int)sel.Cells.Count < 1)
                    {
                        throw new InvalidOperationException("请将光标放入要拆分的单元格。");
                    }
                    sel.Cells[1].Split(sr, sc);
                }
            });
        }

        public void ApplyTableShading(string mode, string colorKey, bool track)
        {
            ExecuteUndoable("设置表格底纹", track, delegate(dynamic doc)
            {
                dynamic tbl = RequireSelectionInTable();
                dynamic sel = _app.Selection;
                int color = ResolveShadingColor(colorKey);

                if (mode == "clear")
                {
                    tbl.Range.Shading.BackgroundPatternColor = WdColorAutomatic;
                    return;
                }
                if (mode == "header")
                {
                    try
                    {
                        dynamic headerRow = tbl.Rows[1];
                        headerRow.Shading.BackgroundPatternColor = color;
                        if (color != WdColorAutomatic)
                        {
                            try { headerRow.Range.Font.Bold = -1; } catch { }
                            try { headerRow.HeadingFormat = -1; } catch { }
                        }
                    }
                    catch
                    {
                        foreach (dynamic cell in tbl.Range.Cells)
                        {
                            try
                            {
                                if (Convert.ToInt32(cell.RowIndex) == 1)
                                {
                                    cell.Shading.BackgroundPatternColor = color;
                                    if (color != WdColorAutomatic)
                                    {
                                        try { cell.Range.Font.Bold = -1; } catch { }
                                    }
                                }
                            }
                            catch { }
                        }
                    }
                    return;
                }
                if (mode == "zebra")
                {
                    int stripe = RgbToWordBgr(0xF8, 0xFA, 0xFC);
                    foreach (dynamic cell in tbl.Range.Cells)
                    {
                        try
                        {
                            int ri = Convert.ToInt32(cell.RowIndex);
                            if (ri >= 2)
                            {
                                cell.Shading.BackgroundPatternColor = (ri % 2 == 1) ? stripe : WdColorAutomatic;
                            }
                        }
                        catch { }
                    }
                    return;
                }
                if (mode == "selection")
                {
                    foreach (dynamic cell in sel.Cells)
                    {
                        try { cell.Shading.BackgroundPatternColor = color; } catch { }
                    }
                }
            });
        }

        public void ApplyTableCellAlignment(int horizAlign, int vertAlign, bool wholeTable, bool track)
        {
            ExecuteUndoable("设置单元格对齐", track, delegate(dynamic doc)
            {
                dynamic tbl = RequireSelectionInTable();
                dynamic sel = _app.Selection;
                dynamic targetRange = wholeTable ? tbl.Range : sel.Range;
                dynamic targetCells = wholeTable ? tbl.Range.Cells : sel.Cells;

                try
                {
                    targetRange.ParagraphFormat.FirstLineIndent = 0f;
                    targetRange.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                    if (wholeTable)
                    {
                        targetRange.ParagraphFormat.LeftIndent = 0f;
                        targetRange.ParagraphFormat.RightIndent = 0f;
                        targetRange.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                        targetRange.ParagraphFormat.CharacterUnitRightIndent = 0f;
                    }
                }
                catch { }

                if (horizAlign >= 0)
                {
                    targetRange.ParagraphFormat.Alignment = horizAlign;
                }
                if (vertAlign >= 0)
                {
                    targetCells.VerticalAlignment = vertAlign;
                }
            });
        }

        public void ApplyTableLayoutAction(string action, bool track)
        {
            ExecuteUndoable("调整表格布局", track, delegate(dynamic doc)
            {
                dynamic tbl = RequireSelectionInTable();
                if (action == "distribute_cols")
                {
                    tbl.Columns.DistributeWidth();
                }
                else if (action == "distribute_rows")
                {
                    tbl.Rows.DistributeHeight();
                }
                else if (action == "autofit_window")
                {
                    tbl.AutoFitBehavior(2);
                }
                else if (action == "autofit_content")
                {
                    tbl.AutoFitBehavior(1);
                }
                else if (action == "center_table")
                {
                    tbl.Rows.Alignment = WdAlignCenter;
                }
                else if (action == "repeat_header")
                {
                    try { tbl.Rows[1].HeadingFormat = -1; } catch { }
                    try { tbl.Rows.AllowBreakAcrossPages = 0; } catch { }
                }
                else if (action == "clear_cell_indent")
                {
                    dynamic pf = tbl.Range.ParagraphFormat;
                    pf.LeftIndent = 0f;
                    pf.RightIndent = 0f;
                    pf.FirstLineIndent = 0f;
                    pf.CharacterUnitLeftIndent = 0f;
                    pf.CharacterUnitRightIndent = 0f;
                    pf.CharacterUnitFirstLineIndent = 0f;
                }
            });
        }

        private int CountExistingCaptions(dynamic doc, string prefix)
        {
            int maxNum = 0;
            try
            {
                int dummy;
                List<string> lines = ExtractCleanNonTableLines(doc, out dummy);
                string pattern = "^" + Regex.Escape(prefix) + @"\s*(\d+)(?!\d)";
                for (int i = 0; i < lines.Count; i++)
                {
                    string t = lines[i];
                    if (t.Length == 0 || t.Length > 100 || t[0] != prefix[0]) continue;
                    Match m = Regex.Match(t, pattern);
                    if (m.Success)
                    {
                        int n;
                        if (int.TryParse(m.Groups[1].Value, out n) && n > maxNum)
                        {
                            maxNum = n;
                        }
                    }
                }
            }
            catch { }
            return maxNum;
        }

        public void InsertImageAtCursor(string filePath, string caption, double widthCm, bool track)
        {
            InsertImageAtCursor(filePath, caption, widthCm, WdAlignCenter, track);
        }

        public void InsertImageAtCursor(string filePath, string caption, double widthCm, int captionAlign, bool track)
        {
            if (!File.Exists(filePath)) throw new FileNotFoundException("图片文件不存在: " + filePath);
            ExecuteUndoable("插入图片与图注", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                sel.Collapse(WdCollapseEnd);
                sel.TypeParagraph();
                dynamic shape = sel.InlineShapes.AddPicture(filePath, false, true, sel.Range);
                ResizeShapeProportionally(shape, (float)CmToPt(Math.Max(2.0, widthCm)));
                dynamic pf = shape.Range.ParagraphFormat;
                pf.CharacterUnitFirstLineIndent = 0f;
                pf.FirstLineIndent = 0f;
                pf.Alignment = WdAlignCenter;
                pf.SpaceBefore = 6f;
                pf.SpaceAfter = 2f;

                if (!string.IsNullOrEmpty(caption))
                {
                    int nextNum = CountExistingCaptions(doc, "图") + 1;
                    string capText = Regex.IsMatch(caption.Trim(), FigLeadPattern) ? caption.Trim() : string.Format("图 {0} {1}", nextNum, caption.Trim());
                    sel.SetRange((int)shape.Range.End, (int)shape.Range.End);
                    sel.TypeParagraph();
                    dynamic cr = sel.Range;
                    int capStart = Convert.ToInt32(cr.Start);
                    cr.Text = capText;
                    cr.Font.NameFarEast = "宋体";
                    cr.Font.NameAscii = "Times New Roman";
                    cr.Font.Size = 10.5f;
                    cr.Font.Bold = -1;
                    cr.ParagraphFormat.FirstLineIndent = 0f;
                    cr.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                    cr.ParagraphFormat.Alignment = captionAlign;
                    cr.ParagraphFormat.SpaceBefore = 2f;
                    cr.ParagraphFormat.SpaceAfter = 6f;
                    BookmarkCaptionPrefix(doc, capStart, capText, "Fig");
                    int capEnd = capStart + capText.Length;
                    sel.SetRange(capEnd, capEnd);
                }
            });
        }

        private static readonly Regex CaptionProseVerbRegex = new Regex(
            @"^(?:所示|给出|展示|表示|表明|对比|显示|取|反映|说明|可见|统计|记录|绘制|列出|汇总|总结|比较|描述|揭示|体现|中|的|为|是|和|与|及|到|至|由|从|在|对|将|把|采用|使用|利用|分别)");

        public static string ClassifyCaptionCandidate(
            string text,
            string kind,
            bool hasAnchorExpectedSide,
            bool hasAnchorOtherSide,
            bool isCentered,
            bool hasBodyFirstLineIndent,
            bool isCaptionStyle,
            bool isBold,
            out int score,
            out string reason)
        {
            score = 0;
            List<string> reasons = new List<string>();
            string t = (text ?? "").Trim();
            if (t.Length == 0)
            {
                reason = "空行";
                return "body_ref";
            }

            bool isFig = (kind == "figure");
            string leadPattern = isFig ? FigLeadPattern : TblLeadPattern;
            string rest = t;
            Match m = Regex.Match(t, leadPattern);
            if (m.Success)
            {
                rest = t.Substring(m.Length).Trim();
            }

            int periodCount = 0;
            int commaCount = 0;
            for (int i = 0; i < t.Length; i++)
            {
                char ch = t[i];
                if (ch == '。' || ch == '！' || ch == '？' || ch == '；') periodCount++;
                else if (ch == '.' && i + 1 < t.Length && t[i + 1] == ' ' && (i == 0 || !char.IsDigit(t[i - 1]))) periodCount++;
                else if (ch == '，' || ch == ',') commaCount++;
            }
            char lastCh = t[t.Length - 1];
            bool endsWithStop = (lastCh == '。' || lastCh == '！' || lastCh == '？' || lastCh == '；' || lastCh == ';');
            bool hasProseVerb = rest.Length > 0 && CaptionProseVerbRegex.IsMatch(rest);

            if (periodCount >= 2) { score -= 5; reasons.Add("含多句句号"); }
            if (hasBodyFirstLineIndent) { score -= 4; reasons.Add("有正文首行缩进"); }
            if (t.Length > 60) { score -= 3; reasons.Add("段落偏长"); }
            if (endsWithStop) { score -= 2; reasons.Add("以句号结尾"); }
            if (hasProseVerb) { score -= 3; reasons.Add("编号后紧跟正文引述词"); }

            if (isCaptionStyle) { score += 5; }
            if (hasAnchorExpectedSide) { score += 4; }
            else if (hasAnchorOtherSide)
            {
                if (!hasBodyFirstLineIndent && periodCount == 0 && t.Length <= 40)
                {
                    score += 1;
                }
                else
                {
                    reasons.Add(isFig ? "图片在下方而非上方" : "表格在上方而非下方");
                }
            }
            else
            {
                reasons.Add(isFig ? "未检测到相邻图片" : "未检测到相邻表格");
            }
            if (isCentered) { score += 3; }
            if (isBold) { score += 1; }
            if (periodCount == 0 && commaCount == 0 && t.Length <= 35) { score += 2; }

            if (score >= 3)
            {
                reason = "";
                return "caption";
            }
            if (score <= -2)
            {
                reason = reasons.Count > 0 ? string.Join("，", reasons.ToArray()) : "疑似正文开头引用";
                return "body_ref";
            }
            reason = reasons.Count > 0 ? string.Join("，", reasons.ToArray()) : "特征不足，请确认是题注还是正文引用";
            return "ambiguous";
        }

        private bool ParaHasImage(dynamic paraRange)
        {
            try
            {
                if (Convert.ToInt32(paraRange.InlineShapes.Count) > 0) return true;
            }
            catch { }
            try
            {
                if (Convert.ToInt32(paraRange.ShapeRange.Count) > 0) return true;
            }
            catch { }
            return false;
        }

        private void CheckNeighborAnchors(dynamic doc, int pStart, int pEnd, string kind, out bool hasExpectedSide, out bool hasOtherSide)
        {
            hasExpectedSide = false;
            hasOtherSide = false;
            bool isFig = (kind == "figure");
            int docEnd = Convert.ToInt32(doc.Content.End);

            // Look immediately ABOVE (skipping empty spacer lines only; stop at any non-empty text paragraph)
            int cursor = pStart;
            for (int step = 0; step < 3 && cursor > 0; step++)
            {
                try
                {
                    dynamic pr = doc.Range(cursor - 1, cursor - 1).Paragraphs[1].Range;
                    int ps = Convert.ToInt32(pr.Start);
                    if (isFig)
                    {
                        if (ParaHasImage(pr)) { hasExpectedSide = true; break; }
                    }
                    else
                    {
                        if (IsRangeInTableFast(pr))
                        {
                            dynamic tbl = pr.Tables[1];
                            if (!IsEquationLayoutTable(tbl) && !IsCoverInfoTable(tbl)) { hasOtherSide = true; break; }
                        }
                    }
                    string txt = (Convert.ToString(pr.Text) ?? "").Replace("\r", "").Replace("\a", "").Replace("\u0001", "").Trim();
                    if (txt.Length > 0) break;
                    if (ps >= cursor) break;
                    cursor = ps;
                }
                catch { break; }
            }

            // Look immediately BELOW (skipping empty spacer lines only; stop at any non-empty text paragraph)
            cursor = pEnd;
            for (int step = 0; step < 3 && cursor < docEnd; step++)
            {
                try
                {
                    dynamic pr = doc.Range(cursor, cursor).Paragraphs[1].Range;
                    int pe = Convert.ToInt32(pr.End);
                    if (isFig)
                    {
                        if (ParaHasImage(pr)) { hasOtherSide = true; break; }
                    }
                    else
                    {
                        if (IsRangeInTableFast(pr))
                        {
                            dynamic tbl = pr.Tables[1];
                            if (!IsEquationLayoutTable(tbl) && !IsCoverInfoTable(tbl)) { hasExpectedSide = true; break; }
                        }
                    }
                    string txt = (Convert.ToString(pr.Text) ?? "").Replace("\r", "").Replace("\a", "").Replace("\u0001", "").Trim();
                    if (txt.Length > 0) break;
                    if (pe <= cursor) break;
                    cursor = pe;
                }
                catch { break; }
            }
        }

        private List<DocumentObjectItem> ScanClassifiedCaptionsInternal(
            dynamic doc,
            string kindFilter,
            out List<CitationAuditItem> ambiguousOut)
        {
            List<DocumentObjectItem> confirmed = new List<DocumentObjectItem>();
            ambiguousOut = new List<CitationAuditItem>();

            bool wantFig = (kindFilter == "all" || kindFilter == "figure");
            bool wantTbl = (kindFilter == "all" || kindFilter == "table");

            // Collect confirmed _WCRef_Fig_/Tbl_ & ignored _WCIgnoreCap_ bookmark spans + Field spans
            List<int[]> confirmedFigSpans = new List<int[]>();
            List<int[]> confirmedTblSpans = new List<int[]>();
            List<int[]> ignoredSpans = new List<int[]>();
            bool prevShowHidden = false;
            bool changedShowHidden = false;
            try
            {
                prevShowHidden = (bool)doc.Bookmarks.ShowHidden;
                if (!prevShowHidden) { doc.Bookmarks.ShowHidden = true; changedShowHidden = true; }
                foreach (dynamic bm in doc.Bookmarks)
                {
                    try
                    {
                        string bn = Convert.ToString(bm.Name) ?? "";
                        dynamic br = bm.Range;
                        int[] sp = new int[] { Convert.ToInt32(br.Start), Convert.ToInt32(br.End) };
                        if (bn.StartsWith("_WCRef_Fig_")) confirmedFigSpans.Add(sp);
                        else if (bn.StartsWith("_WCRef_Tbl_")) confirmedTblSpans.Add(sp);
                        else if (bn.StartsWith("_WCIgnoreCap_")) ignoredSpans.Add(sp);
                    }
                    catch { }
                }
            }
            catch { }
            finally
            {
                if (changedShowHidden) { try { doc.Bookmarks.ShowHidden = prevShowHidden; } catch { } }
            }

            List<int[]> fieldSpans = new List<int[]>();
            try
            {
                int fc = Math.Min((int)doc.Fields.Count, 2000);
                for (int i = 1; i <= fc; i++)
                {
                    try
                    {
                        dynamic f = doc.Fields[i];
                        int cs = Math.Max(0, Convert.ToInt32(f.Code.Start) - 1);
                        int re = Convert.ToInt32(f.Result.End);
                        if (re < cs) re = cs;
                        fieldSpans.Add(new int[] { cs, re });
                    }
                    catch { }
                }
            }
            catch { }

            int totalNonEmpty;
            List<string> lines = ExtractCleanNonTableLines(doc, out totalNonEmpty);
            List<KeyValuePair<int, string>> candidates = new List<KeyValuePair<int, string>>();
            for (int i = 0; i < lines.Count && candidates.Count < 500; i++)
            {
                string t = lines[i];
                if (t.Length == 0 || t.Length > 100) continue;
                if (wantFig && t[0] == '图' && Regex.IsMatch(t, FigLeadPattern))
                {
                    candidates.Add(new KeyValuePair<int, string>(101, t));
                }
                else if (wantTbl && t[0] == '表' && Regex.IsMatch(t, TblLeadPattern))
                {
                    candidates.Add(new KeyValuePair<int, string>(102, t));
                }
            }
            if (candidates.Count == 0) return confirmed;

            List<FoundParagraphInfo> found = LocateCandidateLinesFast(doc, candidates);
            found.Sort(delegate(FoundParagraphInfo a, FoundParagraphInfo b) { return a.RangeStart.CompareTo(b.RangeStart); });

            for (int i = 0; i < found.Count; i++)
            {
                FoundParagraphInfo f = found[i];
                bool isFig = (f.Level == 101);
                string kind = isFig ? "figure" : "table";
                string pattern = isFig ? FigLeadPattern : TblLeadPattern;
                Match m = Regex.Match(f.Text, pattern);
                if (!m.Success) continue;

                int lblStart = f.RangeStart + m.Groups[1].Index;
                int lblEnd = lblStart + m.Groups[1].Length;
                string lbl = Regex.Replace(m.Groups[1].Value.Trim(), @"\s+", " ");
                string numCore = NormalizeObjectNumberKey(m.Groups[2].Value);

                // Skip user-ignored non-captions or paragraphs starting with an active REF field
                if (IsPosInSpans(lblStart, ignoredSpans) || IsPosInSpans(lblStart, fieldSpans)) continue;

                // User-confirmed bookmark override ALWAYS wins
                bool isBookmarked = IsPosInSpans(lblStart, isFig ? confirmedFigSpans : confirmedTblSpans);
                string cls = "caption";
                string reason = "";

                if (!isBookmarked)
                {
                    dynamic pr = f.Range;
                    int pStart = Convert.ToInt32(pr.Start);
                    int pEnd = Convert.ToInt32(pr.End);
                    bool hasExpected = false;
                    bool hasOther = false;
                    CheckNeighborAnchors(doc, pStart, pEnd, kind, out hasExpected, out hasOther);

                    bool isCentered = false;
                    bool hasBodyIndent = false;
                    bool isCapStyle = false;
                    bool isBold = false;
                    try
                    {
                        dynamic pf = pr.ParagraphFormat;
                        isCentered = (Convert.ToInt32(pf.Alignment) == WdAlignCenter);
                        double fli = 0.0;
                        double cuFli = 0.0;
                        try { fli = Convert.ToDouble(pf.FirstLineIndent); } catch { }
                        try { cuFli = Convert.ToDouble(pf.CharacterUnitFirstLineIndent); } catch { }
                        hasBodyIndent = (fli >= 10.0 || cuFli >= 0.8);
                    }
                    catch { }
                    try
                    {
                        string sn = Convert.ToString(pr.Style.NameLocal) ?? "";
                        if (sn.IndexOf("题注") >= 0 || sn.IndexOf("Caption") >= 0) isCapStyle = true;
                    }
                    catch { }
                    try
                    {
                        int bVal = Convert.ToInt32(pr.Font.Bold);
                        isBold = (bVal == -1);
                    }
                    catch { }

                    int score;
                    cls = ClassifyCaptionCandidate(f.Text, kind, hasExpected, hasOther, isCentered, hasBodyIndent, isCapStyle, isBold, out score, out reason);
                }

                if (cls == "caption")
                {
                    DocumentObjectItem obj = new DocumentObjectItem();
                    obj.Kind = kind;
                    obj.Label = lbl;
                    obj.FullText = f.Text;
                    obj.ParagraphIndex = confirmed.Count + 1;
                    obj.RangeStart = f.RangeStart;
                    obj.LabelStart = lblStart;
                    obj.LabelEnd = lblEnd;
                    confirmed.Add(obj);
                }
                else if (cls == "ambiguous")
                {
                    CitationAuditItem amb = new CitationAuditItem();
                    amb.Kind = kind;
                    amb.DetectedRole = "target";
                    amb.ConfirmedRole = "target";
                    amb.IsSuspicious = true;
                    amb.SuspiciousReason = reason;
                    amb.RawText = lbl;
                    amb.OriginalNumber = numCore;
                    amb.ConfirmedNumber = numCore;
                    amb.FullParagraphText = f.Text;
                    amb.ContextPreview = f.Text.Length > 72 ? f.Text.Substring(0, 72) + "…" : f.Text;
                    amb.RangeStart = lblStart;
                    amb.RangeEnd = lblEnd;
                    amb.LabelStart = lblStart;
                    amb.LabelEnd = lblEnd;
                    amb.CanConvert = true;
                    ambiguousOut.Add(amb);
                }
                // "body_ref" is intentionally excluded from captions so ScanFakeCitations flags its leading reference!
            }
            return confirmed;
        }

        public int AlignAllCaptions(string kind, int alignment, bool track)
        {
            int count = 0;
            bool isFigure = (kind == "figure");
            string label = isFigure ? "统一图名对齐" : "统一表题对齐";

            ExecuteUndoable(label, track, true, delegate(dynamic doc)
            {
                List<CitationAuditItem> amb;
                List<DocumentObjectItem> caps = ScanClassifiedCaptionsInternal(doc, kind, out amb);
                for (int i = 0; i < caps.Count; i++)
                {
                    try
                    {
                        dynamic pf = GetParagraphAtRangeStart(doc, caps[i].RangeStart).Range.ParagraphFormat;
                        pf.CharacterUnitLeftIndent = 0f;
                        pf.CharacterUnitRightIndent = 0f;
                        pf.CharacterUnitFirstLineIndent = 0f;
                        pf.LeftIndent = 0f;
                        pf.RightIndent = 0f;
                        pf.FirstLineIndent = 0f;
                        pf.Alignment = alignment;
                        count++;
                    }
                    catch { }
                }
            });
            return count;
        }

        public int FormatAllImagesInDoc(double widthCm, bool track)
        {
            int count = 0;
            ExecuteUndoable("全文图片统一规范", track, true, delegate(dynamic doc)
            {
                foreach (dynamic shape in doc.InlineShapes)
                {
                    try
                    {
                        ResizeShapeProportionally(shape, (float)CmToPt(Math.Max(2.0, widthCm)));
                        dynamic pf = shape.Range.ParagraphFormat;
                        pf.CharacterUnitFirstLineIndent = 0f;
                        pf.FirstLineIndent = 0f;
                        pf.Alignment = WdAlignCenter;
                        count++;
                    }
                    catch { }
                }
            });
            return count;
        }

        public List<DocumentObjectItem> ScanDocumentFiguresAndTables()
        {
            List<DocumentObjectItem> items = new List<DocumentObjectItem>();
            if (!HasActiveDocument()) return items;
            dynamic doc = _app.ActiveDocument;

            List<CitationAuditItem> ambIgnored;
            items.AddRange(ScanClassifiedCaptionsInternal(doc, "all", out ambIgnored));

            // Also detect captionless tables (skipping 1x3 equation layout tables) so users can add a caption & cross-ref in 1 click
            try
            {
                int tblCount = Math.Min((int)doc.Tables.Count, 200);
                for (int t = 1; t <= tblCount; t++)
                {
                    try
                    {
                        dynamic tbl = doc.Tables[t];
                        if (IsEquationLayoutTable(tbl) || IsCoverInfoTable(tbl)) continue;
                        int tblStart = Convert.ToInt32(tbl.Range.Start);
                        bool hasCaption = false;
                        if (tblStart > 0)
                        {
                            try
                            {
                                dynamic prevPara = doc.Range(tblStart - 1, tblStart - 1).Paragraphs[1].Range;
                                string pt = (Convert.ToString(prevPara.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                                if (Regex.IsMatch(pt, TblLeadPattern)) hasCaption = true;
                            }
                            catch { }
                        }
                        if (!hasCaption)
                        {
                            int rCnt = 0;
                            int cCnt = 0;
                            try { rCnt = Convert.ToInt32(tbl.Rows.Count); } catch { }
                            try { cCnt = Convert.ToInt32(tbl.Columns.Count); } catch { }
                            string firstCell = "";
                            try
                            {
                                firstCell = (Convert.ToString(tbl.Cell(1, 1).Range.Text) ?? "").Replace("\r", " ").Replace("\a", "").Trim();
                                if (firstCell.Length > 14) firstCell = firstCell.Substring(0, 14) + "…";
                            }
                            catch { }
                            DocumentObjectItem unc = new DocumentObjectItem();
                            unc.Kind = "table_nocap";
                            unc.Label = "未加表题表";
                            unc.FullText = string.Format("未加表题 ({0}×{1}){2}", rCnt, cCnt, firstCell.Length > 0 ? (" " + firstCell) : "");
                            unc.ParagraphIndex = t;
                            unc.RangeStart = tblStart;
                            items.Add(unc);
                        }
                    }
                    catch { }
                }
            }
            catch { }

            return items;
        }

        public string AddCaptionAboveTable(int tableRangeStart, int captionAlign, bool normalizeTableCenter, bool track)
        {
            string createdLabel = "";
            ExecuteUndoable("在表格上方补加表题", track, delegate(dynamic doc)
            {
                dynamic targetTbl = null;
                int bestDist = int.MaxValue;
                int tblCount = Math.Min((int)doc.Tables.Count, 200);
                for (int t = 1; t <= tblCount; t++)
                {
                    try
                    {
                        dynamic cand = doc.Tables[t];
                        if (IsEquationLayoutTable(cand) || IsCoverInfoTable(cand)) continue;
                        int cs = Convert.ToInt32(cand.Range.Start);
                        int dist = Math.Abs(cs - tableRangeStart);
                        if (dist < bestDist)
                        {
                            bestDist = dist;
                            targetTbl = cand;
                        }
                    }
                    catch { }
                }
                if (targetTbl == null || bestDist > 500)
                {
                    throw new InvalidOperationException("未找到目标表格，请先重新扫描表格。");
                }

                int origTblStart = Convert.ToInt32(targetTbl.Range.Start);
                int nextNum = CountExistingCaptions(doc, "表") + 1;
                createdLabel = "表 " + nextNum;
                string placeholder = "数据表";
                string capText = createdLabel + " " + placeholder;

                // Use Selection.SplitTable() so Word always inserts a REAL paragraph OUTSIDE and ABOVE the table,
                // never inside Cell(1,1) (even when the table starts at position 0 or cursor was inside the table).
                dynamic sel = _app.Selection;
                sel.SetRange(origTblStart, origTblStart);
                sel.SplitTable();

                int newTblStart = Convert.ToInt32(targetTbl.Range.Start);
                int capStart;
                if (newTblStart > origTblStart)
                {
                    capStart = newTblStart - 1;
                }
                else
                {
                    capStart = origTblStart;
                    doc.Range(capStart, capStart).Text = "\r";
                }

                dynamic capIns = doc.Range(capStart, capStart);
                capIns.Text = capText;

                dynamic capR = doc.Range(capStart, capStart + capText.Length);
                capR.Font.NameFarEast = "黑体";
                capR.Font.NameAscii = "Times New Roman";
                capR.Font.NameOther = "Times New Roman";
                capR.Font.Size = 10.5f;
                capR.Font.Bold = -1;
                capR.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                capR.ParagraphFormat.CharacterUnitRightIndent = 0f;
                capR.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                capR.ParagraphFormat.LeftIndent = 0f;
                capR.ParagraphFormat.RightIndent = 0f;
                capR.ParagraphFormat.FirstLineIndent = 0f;
                capR.ParagraphFormat.Alignment = captionAlign;
                capR.ParagraphFormat.SpaceBefore = 6f;
                capR.ParagraphFormat.SpaceAfter = 3f;
                try { capR.ParagraphFormat.KeepWithNext = -1; } catch { }

                if (normalizeTableCenter)
                {
                    try { targetTbl.Rows.Alignment = WdAlignCenter; } catch { }
                }

                int lblEnd = capStart + createdLabel.Length;
                string bmName = ResolveCaptionBookmarkName(doc, "Tbl", nextNum.ToString(), capStart, lblEnd);
                EnsureBookmarkOnRange(doc, bmName, doc.Range(capStart, lblEnd));

                // Highlight placeholder text so user can immediately type the real table title
                try
                {
                    int phStart = capStart + createdLabel.Length + 1;
                    int phEnd = capStart + capText.Length;
                    sel.SetRange(phStart, phEnd);
                }
                catch { }
            });
            return createdLabel;
        }

        public static bool TryParseMainSubNumber(string label, out int mainNum, out int subNum)
        {
            mainNum = 0;
            subNum = 0;
            if (string.IsNullOrEmpty(label)) return false;
            string s = label.Trim();
            if (s.StartsWith("图") || s.StartsWith("表")) s = s.Substring(1).Trim();
            while (s.Length >= 2 &&
                ((s[0] == '(' && s[s.Length - 1] == ')') ||
                 (s[0] == '（' && s[s.Length - 1] == '）') ||
                 (s[0] == '[' && s[s.Length - 1] == ']')))
            {
                s = s.Substring(1, s.Length - 2).Trim();
            }
            Match m = Regex.Match(s, @"^(\d+)\s*[-\u001E\u001F\u00AD\u2010\u2011\u2012–—－−]\s*(\d+)$");
            if (!m.Success) return false;
            if (!int.TryParse(m.Groups[1].Value, out mainNum) || mainNum < 1) return false;
            if (!int.TryParse(m.Groups[2].Value, out subNum) || subNum < 1) return false;
            return true;
        }

        public static bool[] InferChildFlagsFromLabels(List<string> labels)
        {
            if (labels == null || labels.Count == 0) return new bool[0];
            bool[] flags = new bool[labels.Count];
            flags[0] = false;
            int prevMain;
            int prevSub;
            bool prevOk = TryParseMainSubNumber(labels[0], out prevMain, out prevSub);
            for (int i = 1; i < labels.Count; i++)
            {
                int curMain;
                int curSub;
                bool curOk = TryParseMainSubNumber(labels[i], out curMain, out curSub);
                if (prevOk && curOk && curMain == prevMain)
                {
                    flags[i] = true;
                }
                else
                {
                    flags[i] = false;
                }
                prevMain = curMain;
                prevSub = curSub;
                prevOk = curOk;
            }
            return flags;
        }

        public static List<string> ComputeHierarchicalNumbers(bool[] isChildOfPrev)
        {
            List<string> result = new List<string>();
            if (isChildOfPrev == null || isChildOfPrev.Length == 0) return result;
            int n = isChildOfPrev.Length;
            int[] groupId = new int[n];
            int[] subIdx = new int[n];
            Dictionary<int, int> groupCount = new Dictionary<int, int>();

            int curGroup = 1;
            int curSub = 1;
            groupId[0] = curGroup;
            subIdx[0] = curSub;
            groupCount[curGroup] = 1;

            for (int i = 1; i < n; i++)
            {
                if (isChildOfPrev[i])
                {
                    curSub++;
                }
                else
                {
                    curGroup++;
                    curSub = 1;
                }
                groupId[i] = curGroup;
                subIdx[i] = curSub;
                if (groupCount.ContainsKey(curGroup)) groupCount[curGroup]++;
                else groupCount[curGroup] = 1;
            }

            for (int i = 0; i < n; i++)
            {
                int g = groupId[i];
                if (groupCount[g] > 1)
                {
                    result.Add(g + "-" + subIdx[i]);
                }
                else
                {
                    result.Add(g.ToString());
                }
            }
            return result;
        }

        public int RenumberAllCaptions(string kind, bool track)
        {
            return RenumberAllCaptions(kind, true, track);
        }

        public int RenumberAllCaptions(string kind, bool normalizeFormat, bool track)
        {
            int count = 0;
            bool isFig = (kind == "figure");
            string undoLabel = isFig ? "重排全文图编号" : "重排全文表编号";
            ExecuteUndoable(undoLabel, track, true, delegate(dynamic doc)
            {
                count = RenumberCaptionsInternal(doc, kind, -1, null, normalizeFormat);
            });
            return count;
        }

        public int SetCaptionSubordinate(string kind, int itemIndex, bool makeChild, bool track)
        {
            return SetCaptionSubordinate(kind, itemIndex, makeChild, true, track);
        }

        public int SetCaptionSubordinate(string kind, int itemIndex, bool makeChild, bool normalizeFormat, bool track)
        {
            int count = 0;
            string undoLabel = makeChild ? "设为子项编号" : "升为主项编号";
            ExecuteUndoable(undoLabel, track, true, delegate(dynamic doc)
            {
                count = RenumberCaptionsInternal(doc, kind, itemIndex, makeChild, normalizeFormat);
            });
            return count;
        }

        private int RenumberCaptionsInternal(dynamic doc, string kind, int toggleIndex, bool? makeChild, bool normalizeFormat)
        {
            int count = 0;
            bool isFig = (kind == "figure");
            string leadChar = isFig ? "图" : "表";
            string bmPrefix = isFig ? "Fig" : "Tbl";
            string leadPattern = isFig ? FigLeadPattern : TblLeadPattern;

            List<CitationAuditItem> ambIgnored;
            List<DocumentObjectItem> found = ScanClassifiedCaptionsInternal(doc, kind, out ambIgnored);
            if (found.Count == 0) return 0;

            int[] lblStarts = new int[found.Count];
            int[] lblEnds = new int[found.Count];
            bool[] valid = new bool[found.Count];
            List<string> labels = new List<string>();
            List<int> validToFound = new List<int>();
            for (int i = 0; i < found.Count; i++)
            {
                if (found[i].LabelStart >= 0 && found[i].LabelEnd > found[i].LabelStart)
                {
                    lblStarts[i] = found[i].LabelStart;
                    lblEnds[i] = found[i].LabelEnd;
                    valid[i] = true;
                    labels.Add(found[i].Label ?? "");
                    validToFound.Add(i);
                }
            }
            if (labels.Count == 0) return 0;

            bool[] isChild = InferChildFlagsFromLabels(labels);
            if (toggleIndex >= 1 && toggleIndex < isChild.Length && makeChild.HasValue)
            {
                isChild[toggleIndex] = makeChild.Value;
            }
            List<string> newNums = ComputeHierarchicalNumbers(isChild);

            // Preserve existing _WCRef_Fig_* / _WCRef_Tbl_* bookmarks BEFORE mutating text
            string[] preservedNames = new string[found.Count];
            string namePrefix = "_WCRef_" + bmPrefix + "_";
            bool prevShowHidden = false;
            bool changedShowHidden = false;
            try
            {
                prevShowHidden = (bool)doc.Bookmarks.ShowHidden;
                if (!prevShowHidden)
                {
                    doc.Bookmarks.ShowHidden = true;
                    changedShowHidden = true;
                }
                Dictionary<string, string> bmBySpan = new Dictionary<string, string>();
                foreach (dynamic bm in doc.Bookmarks)
                {
                    try
                    {
                        string bn = Convert.ToString(bm.Name) ?? "";
                        if (!bn.StartsWith(namePrefix)) continue;
                        dynamic br = bm.Range;
                        string spanKey = Convert.ToInt32(br.Start) + ":" + Convert.ToInt32(br.End);
                        if (!bmBySpan.ContainsKey(spanKey)) bmBySpan[spanKey] = bn;
                    }
                    catch { }
                }
                for (int i = 0; i < found.Count; i++)
                {
                    if (!valid[i]) continue;
                    string spanKey = lblStarts[i] + ":" + lblEnds[i];
                    string existingName;
                    if (bmBySpan.TryGetValue(spanKey, out existingName))
                    {
                        preservedNames[i] = existingName;
                    }
                }
            }
            catch { }
            finally
            {
                if (changedShowHidden)
                {
                    try { doc.Bookmarks.ShowHidden = prevShowHidden; } catch { }
                }
            }

            // Mutate in reverse document order so earlier offsets stay valid
            for (int v = validToFound.Count - 1; v >= 0; v--)
            {
                int i = validToFound[v];
                string newNum = newNums[v];
                string newPrefix = leadChar + " " + newNum;
                try
                {
                    doc.Range(lblStarts[i], lblEnds[i]).Text = newPrefix;
                    int newEnd = lblStarts[i] + newPrefix.Length;
                    string bmName = !string.IsNullOrEmpty(preservedNames[i])
                        ? preservedNames[i]
                        : MakeSafeBookmarkName(bmPrefix, newNum);
                    EnsureBookmarkOnRange(doc, bmName, doc.Range(lblStarts[i], newEnd));

                    if (normalizeFormat)
                    {
                        try
                        {
                            dynamic capParaRange = doc.Range(lblStarts[i], lblStarts[i]).Paragraphs[1].Range;
                            dynamic cpf = capParaRange.ParagraphFormat;
                            cpf.CharacterUnitLeftIndent = 0f;
                            cpf.CharacterUnitRightIndent = 0f;
                            cpf.CharacterUnitFirstLineIndent = 0f;
                            cpf.LeftIndent = 0f;
                            cpf.RightIndent = 0f;
                            cpf.FirstLineIndent = 0f;
                            cpf.Alignment = WdAlignCenter;
                            capParaRange.Font.NameFarEast = isFig ? "宋体" : "黑体";
                            capParaRange.Font.NameAscii = "Times New Roman";
                            capParaRange.Font.NameOther = "Times New Roman";
                            capParaRange.Font.Size = 10.5f;
                            capParaRange.Font.Bold = -1;

                            if (isFig)
                            {
                                cpf.SpaceBefore = 2f;
                                cpf.SpaceAfter = 6f;
                                int cpStart = Convert.ToInt32(capParaRange.Start);
                                if (cpStart > 0)
                                {
                                    dynamic prevParaRange = doc.Range(cpStart - 1, cpStart - 1).Paragraphs[1].Range;
                                    if (Convert.ToInt32(prevParaRange.InlineShapes.Count) > 0)
                                    {
                                        dynamic ppf = prevParaRange.ParagraphFormat;
                                        ppf.CharacterUnitLeftIndent = 0f;
                                        ppf.CharacterUnitRightIndent = 0f;
                                        ppf.CharacterUnitFirstLineIndent = 0f;
                                        ppf.LeftIndent = 0f;
                                        ppf.RightIndent = 0f;
                                        ppf.FirstLineIndent = 0f;
                                        ppf.Alignment = WdAlignCenter;
                                    }
                                }
                            }
                            else
                            {
                                cpf.SpaceBefore = 6f;
                                cpf.SpaceAfter = 3f;
                                try { cpf.KeepWithNext = -1; } catch { }
                                int cpEnd = Convert.ToInt32(capParaRange.End);
                                int curDocEnd = Convert.ToInt32(doc.Content.End);
                                if (cpEnd < curDocEnd)
                                {
                                    dynamic nextR = doc.Range(cpEnd, cpEnd);
                                    if (IsRangeInTableFast(nextR))
                                    {
                                        try { nextR.Tables[1].Rows.Alignment = WdAlignCenter; } catch { }
                                    }
                                }
                            }
                        }
                        catch { }
                    }
                    count++;
                }
                catch { }
            }

            UpdateRefFieldsInternal(doc);
            return count;
        }

        public void InsertTextAtCursor(string text, bool superscript, bool track)
        {
            ExecuteUndoable("快捷插入", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                sel.Text = text;
                if (superscript)
                {
                    sel.Font.Superscript = -1;
                    sel.Collapse(WdCollapseEnd);
                    sel.Font.Superscript = 0;
                }
                else
                {
                    sel.Collapse(WdCollapseEnd);
                }
            });
        }

        public void JumpToRangeStart(int rangeStart)
        {
            if (!HasActiveDocument()) return;
            dynamic doc = _app.ActiveDocument;
            dynamic r = GetParagraphAtRangeStart(doc, rangeStart).Range;
            r.Select();
            try { _app.ActiveWindow.ScrollIntoView(r, true); } catch { }
        }

        public void JumpToParagraph(int paragraphIndex)
        {
            if (!HasActiveDocument()) return;
            dynamic doc = _app.ActiveDocument;
            if (paragraphIndex < 1 || paragraphIndex > (int)doc.Paragraphs.Count) return;
            dynamic r = doc.Paragraphs[paragraphIndex].Range;
            r.Select();
            try { _app.ActiveWindow.ScrollIntoView(r, true); } catch { }
        }

        private static string MakeSafeBookmarkName(string prefix, string rawKey)
        {
            string normalized = (rawKey ?? "").Replace('–', '-').Replace('—', '-').Replace('－', '-').Replace('−', '-');
            normalized = Regex.Replace(normalized, @"[\s\-.]+", "_");
            string cleanKey = Regex.Replace(normalized, @"[^A-Za-z0-9_]", "");
            if (cleanKey.Length == 0) cleanKey = "0";
            string name = "_WCRef_" + prefix + "_" + cleanKey;
            if (name.Length > 38) name = name.Substring(0, 38);
            return name;
        }

        private void EnsureBookmarkOnRange(dynamic doc, string bookmarkName, dynamic range)
        {
            doc.Bookmarks.Add(bookmarkName, range);
        }

        private void BookmarkCaptionPrefix(dynamic doc, int capStart, string capText, string prefix)
        {
            try
            {
                string pat = prefix == "Tbl" ? TblLeadPattern : FigLeadPattern;
                Match m = Regex.Match(capText, pat);
                if (!m.Success) return;
                int lblStart = capStart + m.Groups[1].Index;
                int lblEnd = lblStart + m.Groups[1].Length;
                string numKey = NormalizeObjectNumberKey(m.Groups[2].Value);
                string bmName = ResolveCaptionBookmarkName(doc, prefix, numKey, lblStart, lblEnd);
                EnsureBookmarkOnRange(doc, bmName, doc.Range(lblStart, lblEnd));
            }
            catch { }
        }

        private string ResolveCaptionBookmarkName(dynamic doc, string prefix, string digits, int lblStart, int lblEnd)
        {
            string namePrefix = "_WCRef_" + prefix + "_";
            bool prevShowHidden = false;
            bool changedShowHidden = false;
            try
            {
                prevShowHidden = (bool)doc.Bookmarks.ShowHidden;
                if (!prevShowHidden)
                {
                    doc.Bookmarks.ShowHidden = true;
                    changedShowHidden = true;
                }
                foreach (dynamic bm in doc.Bookmarks)
                {
                    try
                    {
                        string bn = Convert.ToString(bm.Name) ?? "";
                        if (!bn.StartsWith(namePrefix)) continue;
                        dynamic br = bm.Range;
                        if (Convert.ToInt32(br.Start) == lblStart && Convert.ToInt32(br.End) == lblEnd)
                        {
                            return bn;
                        }
                    }
                    catch { }
                }
            }
            catch { }
            finally
            {
                if (changedShowHidden)
                {
                    try { doc.Bookmarks.ShowHidden = prevShowHidden; } catch { }
                }
            }

            string baseName = MakeSafeBookmarkName(prefix, digits);
            try
            {
                if ((bool)doc.Bookmarks.Exists(baseName))
                {
                    dynamic existing = doc.Bookmarks[baseName].Range;
                    if (Convert.ToInt32(existing.Start) != lblStart || Convert.ToInt32(existing.End) != lblEnd)
                    {
                        return MakeSafeBookmarkName(prefix, digits + "_" + lblStart);
                    }
                }
            }
            catch { }
            return baseName;
        }

        private void InsertRefFieldAtRange(dynamic doc, dynamic insertRange, string bookmarkName, bool superscript)
        {
            if (superscript)
            {
                insertRange.Font.Superscript = -1;
                insertRange.Font.NameAscii = "Times New Roman";
            }
            dynamic fld = doc.Fields.Add(insertRange, WdFieldRef, bookmarkName + " \\h", true);
            try { fld.Update(); } catch { }
            if (superscript)
            {
                try
                {
                    fld.Result.Font.Superscript = -1;
                    fld.Result.Font.NameAscii = "Times New Roman";
                }
                catch { }
            }
            try
            {
                dynamic afterR = fld.Result.Duplicate;
                afterR.Collapse(WdCollapseEnd);
                int afterPos = Convert.ToInt32(afterR.End);
                int maxPos = Convert.ToInt32(doc.Content.End) - 1;
                if (afterPos < maxPos) afterPos++;
                _app.Selection.SetRange(afterPos, afterPos);
                _app.Selection.Font.Superscript = 0;
            }
            catch { }
        }

        private void UpdateRefFieldsInternal(dynamic doc)
        {
            try
            {
                foreach (dynamic f in doc.Fields)
                {
                    try
                    {
                        if (Convert.ToInt32(f.Type) == WdFieldRef)
                        {
                            f.Update();
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        public void InsertObjectCrossReference(string kind, string label, string fullText, int targetRangeStart, bool track)
        {
            ExecuteUndoable("插入交叉引用 " + label, track, delegate(dynamic doc)
            {
                int insStart = Convert.ToInt32(_app.Selection.Start);
                int insEnd = Convert.ToInt32(_app.Selection.End);
                bool isFig = (kind == "figure");
                string prefix = isFig ? "Fig" : "Tbl";
                string leadPattern = isFig ? FigLeadPattern : TblLeadPattern;

                dynamic targetPara = GetParagraphAtRangeStart(doc, targetRangeStart);
                dynamic targetRange = targetPara.Range;
                string paraRaw = Convert.ToString(targetRange.Text) ?? "";
                Match m = Regex.Match(paraRaw, leadPattern);

                string expectedKey = NormalizeObjectNumberKey(label ?? "");
                bool matched = m.Success && (expectedKey.Length == 0 || NormalizeObjectNumberKey(m.Groups[2].Value) == expectedKey);
                if (!matched && !string.IsNullOrEmpty(fullText))
                {
                    List<KeyValuePair<int, string>> cands = new List<KeyValuePair<int, string>>();
                    cands.Add(new KeyValuePair<int, string>(isFig ? 101 : 102, fullText.Trim()));
                    List<FoundParagraphInfo> found = LocateCandidateLinesFast(doc, cands);
                    if (found.Count > 0)
                    {
                        targetRange = found[0].Range;
                        paraRaw = Convert.ToString(targetRange.Text) ?? "";
                        m = Regex.Match(paraRaw, leadPattern);
                        matched = m.Success;
                    }
                }

                if (!matched)
                {
                    throw new InvalidOperationException("未找到目标题注「" + label + "」，请先重新扫描图表。");
                }

                int pStart = Convert.ToInt32(targetRange.Start);
                int lblStart = pStart + m.Groups[1].Index;
                int lblEnd = lblStart + m.Groups[1].Length;
                string numKey = NormalizeObjectNumberKey(m.Groups[2].Value);
                string bmName = ResolveCaptionBookmarkName(doc, prefix, numKey, lblStart, lblEnd);
                EnsureBookmarkOnRange(doc, bmName, doc.Range(lblStart, lblEnd));

                int docEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                insStart = Math.Max(0, Math.Min(insStart, docEnd));
                insEnd = Math.Max(insStart, Math.Min(insEnd, docEnd));
                if (insEnd > insStart)
                {
                    string selTxt = Convert.ToString(doc.Range(insStart, insEnd).Text) ?? "";
                    if (selTxt.EndsWith("\r")) insEnd = Math.Max(insStart, insEnd - 1);
                }
                InsertRefFieldAtRange(doc, doc.Range(insStart, insEnd), bmName, false);
            });
        }

        private bool IsEquationLayoutTable(dynamic tbl)
        {
            try
            {
                if (tbl == null) return false;
                if ((int)tbl.Rows.Count == 1 && (int)tbl.Columns.Count == 3 && (int)tbl.Range.OMaths.Count > 0)
                {
                    return true;
                }
            }
            catch { }
            return false;
        }

        // Unified complex numbering grammar for figures, tables & equations
        // Supports: 4-1, 4.1, 4–1, 4－1, Word non-breaking hyphen \x1E / \u2011, 2.3.1, A-1, A.2, S1, 4-1a, 4-1(a), 4-1（a）
        private const string ComplexNumCore = @"(?:[A-Za-z]\s*[-\u001E\u001F\u00AD\u2010\u2011\u2012–—－−.]?\s*)?\d{1,3}(?:\s*[-\u001E\u001F\u00AD\u2010\u2011\u2012–—－−.]\s*\d{1,3}){0,3}(?:\s*[（(][a-zA-Z][）)]|[a-z](?![a-zA-Z]))?";
        private const string FigLeadPattern = @"^\s*(图\s*(" + ComplexNumCore + @"))(?!\d)";
        private const string TblLeadPattern = @"^\s*(表\s*(" + ComplexNumCore + @"))(?!\d)";
        private const string FigRefPattern = @"^(图\s*(" + ComplexNumCore + @"))(?!\d)";
        private const string TblRefPattern = @"^(表\s*(" + ComplexNumCore + @"))(?!\d)";

        public static string NormalizeObjectNumberKey(string rawNum)
        {
            if (string.IsNullOrEmpty(rawNum)) return "";
            string s = rawNum.Trim();
            s = s.Replace('\u001E', '-').Replace('\u001F', '-').Replace('\u00AD', '-');
            s = s.Replace('\u2010', '-').Replace('\u2011', '-').Replace('\u2012', '-');
            s = s.Replace('–', '-').Replace('—', '-').Replace('－', '-').Replace('−', '-');
            s = s.Replace('（', '(').Replace('）', ')');
            s = Regex.Replace(s, @"\s+", "");
            while (s.Length >= 2 && ((s[0] == '(' && s[s.Length - 1] == ')') || (s[0] == '[' && s[s.Length - 1] == ']')))
            {
                s = s.Substring(1, s.Length - 2);
            }
            if (s.Length > 1 && (s[0] == '图' || s[0] == '表')) s = s.Substring(1);
            return s.ToUpperInvariant();
        }

        public static string StripSubSuffixFromKey(string normKey, out string suffixRaw)
        {
            suffixRaw = "";
            if (string.IsNullOrEmpty(normKey)) return "";
            Match mParen = Regex.Match(normKey, @"^(.+?)(\([A-Z]\))$");
            if (mParen.Success && mParen.Groups[1].Value.Length > 0)
            {
                suffixRaw = mParen.Groups[2].Value;
                return mParen.Groups[1].Value;
            }
            Match mLetter = Regex.Match(normKey, @"^(.*\d)([A-Z])$");
            if (mLetter.Success && mLetter.Groups[1].Value.Length > 0)
            {
                suffixRaw = mLetter.Groups[2].Value;
                return mLetter.Groups[1].Value;
            }
            return "";
        }

        public static bool TryResolveTargetObject<T>(string rawNum, Dictionary<string, T> map, out T matchedObj, out string matchedKey, out bool matchedViaSubBase)
        {
            matchedObj = default(T);
            matchedKey = "";
            matchedViaSubBase = false;
            if (map == null || map.Count == 0 || string.IsNullOrEmpty(rawNum)) return false;

            string norm = NormalizeObjectNumberKey(rawNum);
            if (norm.Length == 0) return false;

            // Tier 1: Exact normalized match
            if (map.TryGetValue(norm, out matchedObj))
            {
                matchedKey = norm;
                return true;
            }

            // Tier 2: Subfigure / sub-equation suffix fallback (e.g. "4-1(a)" -> "4-1")
            string subSuffix;
            string baseKey = StripSubSuffixFromKey(norm, out subSuffix);
            if (baseKey.Length > 0 && map.TryGetValue(baseKey, out matchedObj))
            {
                matchedKey = baseKey;
                matchedViaSubBase = true;
                return true;
            }

            // Tier 3: Separator-tolerant fallback ('-' <-> '.')
            string altDash = norm.Replace('.', '-');
            string altDot = norm.Replace('-', '.');
            if (altDash != norm && map.TryGetValue(altDash, out matchedObj))
            {
                matchedKey = altDash;
                return true;
            }
            if (altDot != norm && map.TryGetValue(altDot, out matchedObj))
            {
                matchedKey = altDot;
                return true;
            }
            if (baseKey.Length > 0)
            {
                string bDash = baseKey.Replace('.', '-');
                string bDot = baseKey.Replace('-', '.');
                if (bDash != baseKey && map.TryGetValue(bDash, out matchedObj))
                {
                    matchedKey = bDash;
                    matchedViaSubBase = true;
                    return true;
                }
                if (bDot != baseKey && map.TryGetValue(bDot, out matchedObj))
                {
                    matchedKey = bDot;
                    matchedViaSubBase = true;
                    return true;
                }
            }
            return false;
        }

        private const string EqFalsePrefixChars = "方模格形款样招套制";

        public static bool ExtractEquationFakeRef(string textAtKeyword, bool hasGongPrefix, string prevChar, out string rawMatch, out string numText, out string eqPrefix)
        {
            rawMatch = "";
            numText = "";
            eqPrefix = "";
            if (string.IsNullOrEmpty(textAtKeyword)) return false;

            Match mEq = Regex.Match(textAtKeyword, @"^(Eq\.?)\s*[（(\[]\s*(" + ComplexNumCore + @")\s*[）)\]]", RegexOptions.IgnoreCase);
            if (mEq.Success)
            {
                eqPrefix = mEq.Groups[1].Value;
                numText = mEq.Groups[2].Value;
                rawMatch = mEq.Value;
                return true;
            }

            Match mFang = Regex.Match(textAtKeyword, @"^(方程)\s*[（(\[]\s*(" + ComplexNumCore + @")\s*[）)\]]");
            if (mFang.Success)
            {
                eqPrefix = "方程";
                numText = mFang.Groups[2].Value;
                rawMatch = mFang.Value;
                return true;
            }

            Match mFangBare = Regex.Match(textAtKeyword, @"^(方程)\s*(" + ComplexNumCore + @")(?!\d)");
            if (mFangBare.Success)
            {
                eqPrefix = "方程";
                numText = mFangBare.Groups[2].Value;
                rawMatch = mFangBare.Value;
                return true;
            }

            Match mShiParen = Regex.Match(textAtKeyword, @"^式\s*[（(\[]\s*(" + ComplexNumCore + @")\s*[）)\]]");
            if (mShiParen.Success)
            {
                eqPrefix = hasGongPrefix ? "公式" : "式";
                numText = mShiParen.Groups[1].Value;
                rawMatch = (hasGongPrefix ? "公" : "") + mShiParen.Value;
                return true;
            }

            if (!hasGongPrefix && !string.IsNullOrEmpty(prevChar) && EqFalsePrefixChars.IndexOf(prevChar[0]) >= 0)
            {
                return false;
            }

            Match mShiBare = Regex.Match(textAtKeyword, @"^式\s*(" + ComplexNumCore + @")(?!\d)");
            if (mShiBare.Success)
            {
                eqPrefix = hasGongPrefix ? "公式" : "式";
                numText = mShiBare.Groups[1].Value;
                rawMatch = (hasGongPrefix ? "公" : "") + mShiBare.Value;
                return true;
            }
            return false;
        }

        private static readonly Regex EqNumberRegex = new Regex(@"([（(\[]\s*(" + ComplexNumCore + @")\s*[）)\]])");
        private static readonly Regex EqNumberExactRegex = new Regex(@"^\s*([（(\[]\s*(" + ComplexNumCore + @")\s*[）)\]])\s*$");

        private static string CleanMathPreview(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "[空白公式]";
            string t = raw.Replace("\r", " ").Replace("\n", " ").Replace("\a", " ").Replace("\u200B", "");
            t = Regex.Replace(t, @"\s+", " ").Trim();
            if (t.Length == 0) return "[空白公式]";
            if (t.Length > 40) t = t.Substring(0, 40) + "…";
            return t;
        }

        private void FindEquationNumberForOMath(dynamic om, out string label, out string digits, out int labelStart, out int labelEnd)
        {
            label = "";
            digits = "";
            labelStart = -1;
            labelEnd = -1;
            try
            {
                dynamic r = om.Range;
                int omEnd = Convert.ToInt32(r.End);

                if (IsRangeInTableFast(r))
                {
                    try
                    {
                        dynamic tbl = r.Tables[1];
                        int colCount = Convert.ToInt32(tbl.Columns.Count);
                        int rowIdx = 1;
                        try { rowIdx = Convert.ToInt32(r.Cells[1].RowIndex); } catch { }
                        if (colCount >= 2)
                        {
                            dynamic rightCell = tbl.Cell(rowIdx, colCount).Range;
                            int cStart = Convert.ToInt32(rightCell.Start);
                            string cRaw = Convert.ToString(rightCell.Text) ?? "";
                            string cTrim = cRaw.TrimEnd('\r', '\a', ' ', '\t');
                            Match m = EqNumberExactRegex.Match(cTrim);
                            if (m.Success)
                            {
                                label = m.Groups[1].Value;
                                digits = m.Groups[2].Value;
                                labelStart = cStart + m.Groups[1].Index;
                                labelEnd = labelStart + m.Groups[1].Length;
                                return;
                            }
                        }
                    }
                    catch { }
                }

                // Fallback: trailing (N) in the same paragraph after the OMath range
                try
                {
                    dynamic pr = r.Paragraphs[1].Range;
                    int pStart = Convert.ToInt32(pr.Start);
                    string pRaw = Convert.ToString(pr.Text) ?? "";
                    int searchFrom = Math.Max(0, Math.Min(pRaw.Length, omEnd - pStart));
                    string tail = pRaw.Substring(searchFrom);
                    Match m = Regex.Match(tail, @"([（(\[]\s*(" + ComplexNumCore + @")\s*[）)\]])[\s\r\a]*$");
                    if (m.Success)
                    {
                        label = m.Groups[1].Value;
                        digits = m.Groups[2].Value;
                        labelStart = pStart + searchFrom + m.Groups[1].Index;
                        labelEnd = labelStart + m.Groups[1].Length;
                    }
                }
                catch { }
            }
            catch { }
        }

        private List<DocumentObjectItem> ScanDocumentEquationsInternal(dynamic doc)
        {
            List<DocumentObjectItem> items = new List<DocumentObjectItem>();
            try
            {
                int total = (int)doc.OMaths.Count;
                int limit = Math.Min(total, 500);
                for (int i = 1; i <= limit; i++)
                {
                    try
                    {
                        dynamic om = doc.OMaths[i];
                        dynamic r = om.Range;
                        int eqStart = Convert.ToInt32(r.Start);
                        string preview = CleanMathPreview(Convert.ToString(r.Text) ?? "");

                        string numLabel;
                        string numDigits;
                        int lblStart;
                        int lblEnd;
                        FindEquationNumberForOMath(om, out numLabel, out numDigits, out lblStart, out lblEnd);

                        bool hasNum = lblStart >= 0 && lblEnd > lblStart && numLabel.Length > 0;
                        DocumentObjectItem obj = new DocumentObjectItem();
                        obj.Kind = "equation";
                        obj.Label = hasNum ? numLabel : ("公式 #" + i);
                        obj.FullText = hasNum ? (numLabel + "  " + preview) : ("未编号 #" + i + "  " + preview);
                        obj.ParagraphIndex = i;
                        obj.RangeStart = eqStart;
                        obj.LabelStart = lblStart;
                        obj.LabelEnd = lblEnd;
                        items.Add(obj);
                    }
                    catch { }
                }
            }
            catch { }
            return items;
        }

        public List<DocumentObjectItem> ScanDocumentEquations()
        {
            if (!HasActiveDocument()) return new List<DocumentObjectItem>();
            return ScanDocumentEquationsInternal(_app.ActiveDocument);
        }

        private int GetNextEquationNumber(dynamic doc)
        {
            int maxNum = 0;
            List<DocumentObjectItem> existing = ScanDocumentEquationsInternal(doc);
            for (int i = 0; i < existing.Count; i++)
            {
                if (existing[i].LabelStart < 0) continue;
                Match m = Regex.Match(existing[i].Label ?? "", @"\d+");
                if (m.Success)
                {
                    int val;
                    if (int.TryParse(m.Value, out val) && val > maxNum)
                    {
                        maxNum = val;
                    }
                }
            }
            return maxNum + 1;
        }

        public string InsertNativeEquationAtCursor(string expression, bool numbered, bool inlineMode, bool track)
        {
            string raw = (expression ?? "").Trim();
            string linear = raw.Length > 0 ? ChineseTypography.LatexToWordMathLinear(raw) : "";
            string assignedLabel = "";

            ExecuteUndoable("插入原生公式", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                int docEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);

                // If the cursor is currently inside a numbered equation layout table,
                // step outside after it when inserting a new equation table so tables never nest.
                if (numbered && IsRangeInTableFast(sel.Range))
                {
                    try
                    {
                        dynamic curTbl = sel.Range.Tables[1];
                        if (IsEquationLayoutTable(curTbl))
                        {
                            int afterOuter = Convert.ToInt32(curTbl.Range.End);
                            int curDocEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                            if (afterOuter >= curDocEnd)
                            {
                                dynamic br = doc.Range(curDocEnd, curDocEnd);
                                br.InsertParagraphAfter();
                                afterOuter = curDocEnd + 1;
                            }
                            sel.SetRange(afterOuter, afterOuter);
                        }
                    }
                    catch { }
                }

                if (numbered)
                {
                    int nextNum = GetNextEquationNumber(doc);
                    assignedLabel = "(" + nextNum + ")";

                    // Ensure table starts on a clean paragraph
                    int insPos = Convert.ToInt32(sel.Start);
                    int selEnd = Convert.ToInt32(sel.End);
                    if (selEnd > insPos)
                    {
                        string selTxt = Convert.ToString(sel.Text) ?? "";
                        if (selTxt.EndsWith("\r")) selEnd = Math.Max(insPos, selEnd - 1);
                        if (selEnd > insPos) doc.Range(insPos, selEnd).Delete();
                    }
                    try
                    {
                        dynamic curPara = sel.Paragraphs[1].Range;
                        string curTxt = (Convert.ToString(curPara.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                        if (curTxt.Length > 0)
                        {
                            int pEnd = Convert.ToInt32(curPara.End) - 1;
                            if (pEnd >= 0)
                            {
                                dynamic breakR = doc.Range(pEnd, pEnd);
                                breakR.InsertParagraphAfter();
                                sel.SetRange(pEnd + 1, pEnd + 1);
                            }
                        }
                    }
                    catch { }

                    int newOmStart;
                    int newOmEnd;
                    dynamic tbl = BuildNumberedEquationTable(doc, sel.Range, assignedLabel, linear, out newOmStart, out newOmEnd, true);
                    if (linear.Length == 0)
                    {
                        try { sel.SetRange(newOmStart, newOmEnd); } catch { }
                    }
                    else
                    {
                        // Move cursor to clean paragraph right after the equation table
                        try
                        {
                            int afterTbl = Convert.ToInt32(tbl.Range.End);
                            int curDocEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                            if (afterTbl >= curDocEnd)
                            {
                                dynamic afterR = doc.Range(curDocEnd, curDocEnd);
                                afterR.InsertParagraphAfter();
                                afterTbl = curDocEnd + 1;
                            }
                            sel.SetRange(afterTbl, afterTbl);
                        }
                        catch { }
                    }
                }
                else
                {
                    int insStart = Convert.ToInt32(sel.Start);
                    int insEnd = Convert.ToInt32(sel.End);
                    insStart = Math.Max(0, Math.Min(insStart, docEnd));
                    insEnd = Math.Max(insStart, Math.Min(insEnd, docEnd));
                    if (insEnd > insStart)
                    {
                        string selTxt = Convert.ToString(doc.Range(insStart, insEnd).Text) ?? "";
                        if (selTxt.EndsWith("\r")) insEnd = Math.Max(insStart, insEnd - 1);
                        if (insEnd > insStart && linear.Length > 0) doc.Range(insStart, insEnd).Delete();
                        else if (insEnd > insStart && linear.Length == 0) insStart = insEnd;
                    }

                    if (linear.Length == 0)
                    {
                        sel.SetRange(insStart, insStart);
                        dynamic added = sel.OMaths.Add(sel.Range);
                        try { added.OMaths[1].Type = inlineMode ? WdOMathInline : WdOMathDisplay; } catch { }
                        try
                        {
                            dynamic omRange = added.OMaths[1].Range;
                            sel.SetRange(Convert.ToInt32(omRange.Start), Convert.ToInt32(omRange.End));
                        }
                        catch { }
                    }
                    else
                    {
                        dynamic rEq = doc.Range(insStart, insStart);
                        rEq.Text = linear;
                        dynamic added = doc.OMaths.Add(rEq);
                        dynamic om = added.OMaths[1];
                        try { om.Type = inlineMode ? WdOMathInline : WdOMathDisplay; } catch { }
                        om.BuildUp();
                        try
                        {
                            int afterOm = Convert.ToInt32(om.Range.End);
                            sel.SetRange(afterOm, afterOm);
                        }
                        catch { }
                    }
                }
            });

            if (linear.Length == 0)
            {
                try { _app.ActiveWindow.Activate(); } catch { }
            }

            return assignedLabel;
        }

        public void InsertEquationCrossReference(string label, int eqRangeStart, int labelStart, int labelEnd, bool withShiPrefix, bool track)
        {
            ExecuteUndoable("插入公式交叉引用 " + label, track, delegate(dynamic doc)
            {
                int insStart = Convert.ToInt32(_app.Selection.Start);
                int insEnd = Convert.ToInt32(_app.Selection.End);

                int foundStart = -1;
                int foundEnd = -1;
                string digits = "";

                int docEnd = Convert.ToInt32(doc.Content.End);
                if (labelStart >= 0 && labelEnd > labelStart && labelEnd <= docEnd)
                {
                    try
                    {
                        string t = Convert.ToString(doc.Range(labelStart, labelEnd).Text) ?? "";
                        Match m = EqNumberExactRegex.Match(t);
                        if (m.Success)
                        {
                            foundStart = labelStart + m.Groups[1].Index;
                            foundEnd = foundStart + m.Groups[1].Length;
                            digits = m.Groups[2].Value;
                        }
                    }
                    catch { }
                }

                if (foundStart < 0)
                {
                    List<DocumentObjectItem> eqs = ScanDocumentEquationsInternal(doc);
                    DocumentObjectItem best = null;
                    int bestDist = int.MaxValue;
                    for (int i = 0; i < eqs.Count; i++)
                    {
                        if (eqs[i].LabelStart < 0) continue;
                        int dist = Math.Abs(eqs[i].RangeStart - eqRangeStart);
                        if (dist < bestDist)
                        {
                            bestDist = dist;
                            best = eqs[i];
                        }
                    }
                    if (best != null && bestDist < 200)
                    {
                        Match m = EqNumberRegex.Match(best.Label ?? "");
                        if (m.Success)
                        {
                            foundStart = best.LabelStart;
                            foundEnd = best.LabelEnd;
                            digits = m.Groups[2].Value;
                        }
                    }
                }

                if (foundStart < 0 || foundEnd <= foundStart)
                {
                    throw new InvalidOperationException("该公式尚未编号，请先使用「插入居中编号公式」或为公式添加 (1) 编号后再插交叉引用。");
                }

                string safeKey = NormalizeObjectNumberKey(digits);
                string bmName = ResolveCaptionBookmarkName(doc, "Eq", safeKey, foundStart, foundEnd);
                EnsureBookmarkOnRange(doc, bmName, doc.Range(foundStart, foundEnd));

                int maxPos = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                insStart = Math.Max(0, Math.Min(insStart, maxPos));
                insEnd = Math.Max(insStart, Math.Min(insEnd, maxPos));
                if (insEnd > insStart)
                {
                    string selTxt = Convert.ToString(doc.Range(insStart, insEnd).Text) ?? "";
                    if (selTxt.EndsWith("\r")) insEnd = Math.Max(insStart, insEnd - 1);
                    if (insEnd > insStart) doc.Range(insStart, insEnd).Delete();
                }

                if (withShiPrefix)
                {
                    dynamic shiR = doc.Range(insStart, insStart);
                    shiR.Text = "式";
                    insStart += 1;
                }

                InsertRefFieldAtRange(doc, doc.Range(insStart, insStart), bmName, false);
            });
        }

        private dynamic BuildNumberedEquationTable(dynamic doc, dynamic insertRange, string labelText, string linear, out int omStart, out int omEnd, bool createBookmark)
        {
            omStart = 0;
            omEnd = 0;
            dynamic tbl = doc.Tables.Add(insertRange, 1, 3);
            NormalizeEquationTableFormatting(doc, tbl);

            // Cell (1, 3): right-aligned equation number + optional hidden bookmark
            dynamic c3 = tbl.Cell(1, 3);
            c3.VerticalAlignment = WdCellAlignVerticalCenter;
            c3.Range.ParagraphFormat.Alignment = WdAlignRight;
            dynamic rNum = c3.Range;
            rNum.Collapse(WdCollapseStart);
            int lblStart = Convert.ToInt32(rNum.Start);
            rNum.Text = labelText;
            rNum.Font.NameAscii = "Times New Roman";
            rNum.Font.NameOther = "Times New Roman";
            rNum.Font.NameFarEast = "宋体";
            rNum.Font.Size = 10.5f;
            if (createBookmark)
            {
                int lblEnd = lblStart + labelText.Length;
                string key = NormalizeObjectNumberKey(labelText);
                string bmName = ResolveCaptionBookmarkName(doc, "Eq", key, lblStart, lblEnd);
                EnsureBookmarkOnRange(doc, bmName, doc.Range(lblStart, lblEnd));
            }

            // Cell (1, 2): centered native Word OMath
            dynamic c2 = tbl.Cell(1, 2);
            c2.VerticalAlignment = WdCellAlignVerticalCenter;
            c2.Range.ParagraphFormat.Alignment = WdAlignCenter;
            int c2Start = Convert.ToInt32(c2.Range.Start);

            if (string.IsNullOrEmpty(linear))
            {
                dynamic sel = _app.Selection;
                sel.SetRange(c2Start, c2Start);
                dynamic added = sel.OMaths.Add(sel.Range);
                try { added.OMaths[1].Type = WdOMathDisplay; } catch { }
                try
                {
                    dynamic omRange = added.OMaths[1].Range;
                    omStart = Convert.ToInt32(omRange.Start);
                    omEnd = Convert.ToInt32(omRange.End);
                }
                catch { }
            }
            else
            {
                dynamic rEq = doc.Range(c2Start, c2Start);
                rEq.Text = linear;
                dynamic added = doc.OMaths.Add(rEq);
                dynamic om = added.OMaths[1];
                try { om.Type = WdOMathDisplay; } catch { }
                om.BuildUp();
                try
                {
                    omStart = Convert.ToInt32(om.Range.Start);
                    omEnd = Convert.ToInt32(om.Range.End);
                }
                catch { }
            }
            return tbl;
        }

        private static string StripEqWhitespace(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            return s.Replace(" ", "").Replace("\t", "").Replace("\r", "").Replace("\n", "").Replace("\a", "").Replace("\u00A0", "").Replace("\u3000", "").Replace("\u200B", "");
        }

        private float GetDocPrintableWidthPt(dynamic doc)
        {
            try
            {
                double pw = Convert.ToDouble(doc.PageSetup.PageWidth);
                double lm = Convert.ToDouble(doc.PageSetup.LeftMargin);
                double rm = Convert.ToDouble(doc.PageSetup.RightMargin);
                double usable = pw - lm - rm;
                if (usable >= 240.0 && usable <= 900.0) return (float)usable;
            }
            catch { }
            return 415.0f;
        }

        private void NormalizeEquationTableFormatting(dynamic doc, dynamic tbl)
        {
            float pageWpt = GetDocPrintableWidthPt(doc);
            float wSide = Math.Max(66f, (float)Math.Round(pageWpt * 0.15f, 1));
            float wMid = Math.Max(120f, (float)Math.Round(pageWpt - 2f * wSide, 1));

            try { tbl.Borders.Enable = 0; } catch { }
            try { tbl.AllowAutoFit = false; } catch { }
            try { tbl.AutoFitBehavior(WdAutoFitFixed); } catch { }
            try { tbl.Rows.Alignment = WdAlignCenter; } catch { }
            try
            {
                tbl.PreferredWidthType = WdPreferredWidthPoints;
                tbl.PreferredWidth = pageWpt;
            }
            catch { }
            try
            {
                int colCount = Convert.ToInt32(tbl.Columns.Count);
                if (colCount == 3)
                {
                    float[] widths = new float[] { wSide, wMid, wSide };
                    for (int c = 1; c <= 3; c++)
                    {
                        try
                        {
                            tbl.Columns[c].PreferredWidthType = WdPreferredWidthPoints;
                            tbl.Columns[c].PreferredWidth = widths[c - 1];
                        }
                        catch { }
                        try { tbl.Columns[c].SetWidth(widths[c - 1], WdAdjustNone); } catch { }
                        try
                        {
                            dynamic cell = tbl.Cell(1, c);
                            cell.PreferredWidthType = WdPreferredWidthPoints;
                            cell.PreferredWidth = widths[c - 1];
                            if (c == 3)
                            {
                                try { cell.WordWrap = false; } catch { }
                            }
                        }
                        catch { }
                    }
                }
            }
            catch { }
            try
            {
                dynamic tr = tbl.Range;
                tr.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                tr.ParagraphFormat.CharacterUnitRightIndent = 0f;
                tr.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                tr.ParagraphFormat.LeftIndent = 0f;
                tr.ParagraphFormat.RightIndent = 0f;
                tr.ParagraphFormat.FirstLineIndent = 0f;
                tr.ParagraphFormat.SpaceBefore = 3f;
                tr.ParagraphFormat.SpaceAfter = 3f;
                tr.ParagraphFormat.LineSpacingRule = WdLineSpaceSingle;
                tbl.Range.Cells.VerticalAlignment = WdCellAlignVerticalCenter;
            }
            catch { }
            try
            {
                int colCount = Convert.ToInt32(tbl.Columns.Count);
                if (colCount >= 3)
                {
                    dynamic c2 = tbl.Cell(1, 2);
                    c2.VerticalAlignment = WdCellAlignVerticalCenter;
                    c2.Range.ParagraphFormat.Alignment = WdAlignCenter;
                }
                dynamic c3 = tbl.Cell(1, colCount);
                c3.VerticalAlignment = WdCellAlignVerticalCenter;
                c3.Range.ParagraphFormat.Alignment = WdAlignRight;
            }
            catch { }
        }

        public int RenumberAllEquations(bool track)
        {
            return RenumberAllEquations(true, track);
        }

        public int RenumberAllEquations(bool normalizeFormat, bool track)
        {
            int count = 0;
            ExecuteUndoable("重排全文公式编号", track, true, delegate(dynamic doc)
            {
                count = RenumberEquationsInternal(doc, -1, null, -1, normalizeFormat);
            });
            return count;
        }

        public int SetEquationSubordinate(int numberedIndex, bool makeChild, bool track)
        {
            return SetEquationSubordinate(numberedIndex, makeChild, true, track);
        }

        public int SetEquationSubordinate(int numberedIndex, bool makeChild, bool normalizeFormat, bool track)
        {
            int count = 0;
            string undoLabel = makeChild ? "设为子公式编号" : "升为主公式编号";
            ExecuteUndoable(undoLabel, track, true, delegate(dynamic doc)
            {
                count = RenumberEquationsInternal(doc, numberedIndex, makeChild, -1, normalizeFormat);
            });
            return count;
        }

        public string InsertSubEquationAfter(int parentNumberedIndex, string expression, bool track)
        {
            return InsertSubEquationAfter(parentNumberedIndex, expression, true, track);
        }

        public string InsertSubEquationAfter(int parentNumberedIndex, string expression, bool normalizeFormat, bool track)
        {
            string raw = (expression ?? "").Trim();
            string linear = raw.Length > 0 ? ChineseTypography.LatexToWordMathLinear(raw) : "";
            string assignedLabel = "";
            int targetOmStart = -1;
            int targetOmEnd = -1;

            ExecuteUndoable("添加子公式", track, true, delegate(dynamic doc)
            {
                List<DocumentObjectItem> all = ScanDocumentEquationsInternal(doc);
                List<DocumentObjectItem> numbered = new List<DocumentObjectItem>();
                for (int i = 0; i < all.Count; i++)
                {
                    if (all[i].LabelStart >= 0 && all[i].LabelEnd > all[i].LabelStart)
                    {
                        numbered.Add(all[i]);
                    }
                }
                if (numbered.Count == 0 || parentNumberedIndex < 0 || parentNumberedIndex >= numbered.Count)
                {
                    throw new InvalidOperationException("未找到目标编号公式，请先刷新公式列表。");
                }

                numbered.Sort(delegate(DocumentObjectItem a, DocumentObjectItem b)
                {
                    return a.LabelStart.CompareTo(b.LabelStart);
                });

                List<string> labels = new List<string>();
                for (int i = 0; i < numbered.Count; i++) labels.Add(numbered[i].Label ?? "");
                bool[] isChild = InferChildFlagsFromLabels(labels);

                int groupEndIdx = parentNumberedIndex;
                while (groupEndIdx + 1 < numbered.Count && isChild[groupEndIdx + 1])
                {
                    groupEndIdx++;
                }

                dynamic om = doc.OMaths[numbered[groupEndIdx].ParagraphIndex];
                int tableInsertPos = 0;
                if (IsRangeInTableFast(om.Range))
                {
                    dynamic curTbl = om.Range.Tables[1];
                    int afterPos = Convert.ToInt32(curTbl.Range.End);
                    int curDocEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                    if (afterPos >= curDocEnd)
                    {
                        dynamic endR = doc.Range(curDocEnd, curDocEnd);
                        endR.InsertParagraphAfter();
                        afterPos = curDocEnd + 1;
                    }
                    dynamic spR = doc.Range(afterPos, afterPos);
                    spR.Text = "\r\r";
                    try
                    {
                        dynamic spacerPara = doc.Range(afterPos, afterPos + 1).Paragraphs[1];
                        spacerPara.Format.SpaceBefore = 0f;
                        spacerPara.Format.SpaceAfter = 0f;
                        spacerPara.Format.LineSpacingRule = WdLineSpaceExactly;
                        spacerPara.Format.LineSpacing = 2f;
                        spacerPara.Range.Font.Size = 2f;
                    }
                    catch { }
                    tableInsertPos = afterPos + 1;
                }
                else
                {
                    int afterPos = Convert.ToInt32(om.Range.Paragraphs[1].Range.End);
                    int curDocEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                    if (afterPos >= curDocEnd)
                    {
                        dynamic endR = doc.Range(curDocEnd, curDocEnd);
                        endR.InsertParagraphAfter();
                        afterPos = curDocEnd + 1;
                    }
                    dynamic spR = doc.Range(afterPos, afterPos);
                    spR.Text = "\r";
                    tableInsertPos = afterPos;
                }

                int newOmStart;
                int newOmEnd;
                BuildNumberedEquationTable(doc, doc.Range(tableInsertPos, tableInsertPos), "(999-999)", linear, out newOmStart, out newOmEnd, false);
                targetOmStart = newOmStart;
                targetOmEnd = newOmEnd;

                RenumberEquationsInternal(doc, -1, null, -2, normalizeFormat); // -2 triggers auto-detect "(999-999)" as child of previous

                // Re-read the assigned label of the newly inserted equation
                List<DocumentObjectItem> afterAll = ScanDocumentEquationsInternal(doc);
                List<DocumentObjectItem> afterNum = new List<DocumentObjectItem>();
                for (int i = 0; i < afterAll.Count; i++)
                {
                    if (afterAll[i].LabelStart >= 0 && afterAll[i].LabelEnd > afterAll[i].LabelStart)
                    {
                        afterNum.Add(afterAll[i]);
                    }
                }
                afterNum.Sort(delegate(DocumentObjectItem a, DocumentObjectItem b)
                {
                    return a.LabelStart.CompareTo(b.LabelStart);
                });
                int newIdx = groupEndIdx + 1;
                if (newIdx >= 0 && newIdx < afterNum.Count)
                {
                    assignedLabel = afterNum[newIdx].Label ?? "";
                    targetOmStart = afterNum[newIdx].RangeStart;
                }
            });

            if (linear.Length == 0 && targetOmStart >= 0)
            {
                try
                {
                    if (targetOmEnd >= targetOmStart) _app.Selection.SetRange(targetOmStart, targetOmEnd);
                    else _app.Selection.SetRange(targetOmStart, targetOmStart);
                    _app.ActiveWindow.Activate();
                }
                catch { }
            }
            return assignedLabel;
        }

        private int RenumberEquationsInternal(dynamic doc, int toggleIndex, bool? makeChild, int forceChildAtIndex, bool normalizeFormat)
        {
            int count = 0;
            List<DocumentObjectItem> all = ScanDocumentEquationsInternal(doc);
            List<DocumentObjectItem> numbered = new List<DocumentObjectItem>();
            for (int i = 0; i < all.Count; i++)
            {
                if (all[i].LabelStart >= 0 && all[i].LabelEnd > all[i].LabelStart)
                {
                    numbered.Add(all[i]);
                }
            }
            if (numbered.Count == 0) return 0;

            // Sort ascending by document position so sequential numbers match reading order
            numbered.Sort(delegate(DocumentObjectItem a, DocumentObjectItem b)
            {
                return a.LabelStart.CompareTo(b.LabelStart);
            });

            List<string> labels = new List<string>();
            int tempChildIdx = -1;
            for (int i = 0; i < numbered.Count; i++)
            {
                string lbl = numbered[i].Label ?? "";
                labels.Add(lbl);
                if (forceChildAtIndex == -2 && lbl.Replace(" ", "") == "(999-999)")
                {
                    tempChildIdx = i;
                }
            }

            bool[] isChild = InferChildFlagsFromLabels(labels);
            if (toggleIndex >= 1 && toggleIndex < isChild.Length && makeChild.HasValue)
            {
                isChild[toggleIndex] = makeChild.Value;
            }
            if (forceChildAtIndex >= 1 && forceChildAtIndex < isChild.Length)
            {
                isChild[forceChildAtIndex] = true;
            }
            else if (tempChildIdx >= 1 && tempChildIdx < isChild.Length)
            {
                isChild[tempChildIdx] = true;
            }

            List<string> newNums = ComputeHierarchicalNumbers(isChild);

            // Snapshot layout metadata (in-table vs standalone display paragraph vs inline) BEFORE mutating
            bool[] inTable = new bool[numbered.Count];
            bool[] isStandalonePara = new bool[numbered.Count];
            int[] paraStarts = new int[numbered.Count];
            int[] paraEnds = new int[numbered.Count];
            for (int i = 0; i < numbered.Count; i++)
            {
                try
                {
                    dynamic omR = doc.Range(numbered[i].RangeStart, numbered[i].RangeStart);
                    inTable[i] = IsRangeInTableFast(omR);
                    if (!inTable[i])
                    {
                        dynamic pr = omR.Paragraphs[1].Range;
                        int ps = Convert.ToInt32(pr.Start);
                        int pe = Convert.ToInt32(pr.End);
                        paraStarts[i] = ps;
                        paraEnds[i] = pe;
                        dynamic fullOmR = doc.OMaths[numbered[i].ParagraphIndex].Range;
                        int os = Convert.ToInt32(fullOmR.Start);
                        int oe = Convert.ToInt32(fullOmR.End);
                        int ls = numbered[i].LabelStart;
                        int le = numbered[i].LabelEnd;
                        if (os >= ps && oe >= os && ls >= oe && le <= pe)
                        {
                            string before = StripEqWhitespace(Convert.ToString(doc.Range(ps, os).Text) ?? "");
                            string mid = StripEqWhitespace(Convert.ToString(doc.Range(oe, ls).Text) ?? "");
                            int tailEnd = Math.Max(le, pe - 1);
                            string after = StripEqWhitespace(Convert.ToString(doc.Range(le, tailEnd).Text) ?? "");
                            if (before.Length == 0 && mid.Length == 0 && after.Length == 0)
                            {
                                isStandalonePara[i] = true;
                            }
                        }
                    }
                }
                catch { }
            }

            // Snapshot existing _WCRef_Eq_* bookmarks BEFORE mutating any label text
            string[] preservedNames = new string[numbered.Count];
            bool prevShowHidden = false;
            bool changedShowHidden = false;
            try
            {
                prevShowHidden = (bool)doc.Bookmarks.ShowHidden;
                if (!prevShowHidden)
                {
                    doc.Bookmarks.ShowHidden = true;
                    changedShowHidden = true;
                }
                Dictionary<string, string> bmBySpan = new Dictionary<string, string>();
                foreach (dynamic bm in doc.Bookmarks)
                {
                    try
                    {
                        string bn = Convert.ToString(bm.Name) ?? "";
                        if (!bn.StartsWith("_WCRef_Eq_")) continue;
                        dynamic br = bm.Range;
                        string spanKey = Convert.ToInt32(br.Start) + ":" + Convert.ToInt32(br.End);
                        if (!bmBySpan.ContainsKey(spanKey)) bmBySpan[spanKey] = bn;
                    }
                    catch { }
                }
                for (int i = 0; i < numbered.Count; i++)
                {
                    string spanKey = numbered[i].LabelStart + ":" + numbered[i].LabelEnd;
                    string existingName;
                    if (bmBySpan.TryGetValue(spanKey, out existingName))
                    {
                        preservedNames[i] = existingName;
                    }
                }
            }
            catch { }
            finally
            {
                if (changedShowHidden)
                {
                    try { doc.Bookmarks.ShowHidden = prevShowHidden; } catch { }
                }
            }

            // Mutate in reverse order so earlier character offsets remain valid
            for (int i = numbered.Count - 1; i >= 0; i--)
            {
                string newNum = newNums[i];
                string newLabel = "(" + newNum + ")";
                DocumentObjectItem item = numbered[i];
                string bmName = !string.IsNullOrEmpty(preservedNames[i])
                    ? preservedNames[i]
                    : MakeSafeBookmarkName("Eq", newNum);

                try
                {
                    if (normalizeFormat && !inTable[i] && isStandalonePara[i])
                    {
                        // Convert standalone display equation paragraph to standard centered 1x3 equation table
                        int ps = paraStarts[i];
                        int pe = paraEnds[i];
                        dynamic srcParaR = doc.Range(ps, pe);
                        if (Convert.ToInt32(srcParaR.OMaths.Count) >= 1)
                        {
                            dynamic srcOmRange = srcParaR.OMaths[1].Range;
                            int curDocEnd = Convert.ToInt32(doc.Content.End);
                            bool hasTableBelow = false;
                            if (pe >= curDocEnd)
                            {
                                doc.Range(Math.Max(0, curDocEnd - 1), Math.Max(0, curDocEnd - 1)).InsertParagraphAfter();
                            }
                            else
                            {
                                try { hasTableBelow = IsRangeInTableFast(doc.Range(pe, pe)); } catch { }
                            }

                            dynamic insBreak = doc.Range(pe, pe);
                            insBreak.Text = hasTableBelow ? "\r\r" : "\r";
                            if (hasTableBelow)
                            {
                                try
                                {
                                    dynamic botSpacer = doc.Range(pe + 1, pe + 2).Paragraphs[1];
                                    botSpacer.Format.SpaceBefore = 0f;
                                    botSpacer.Format.SpaceAfter = 0f;
                                    botSpacer.Format.LineSpacingRule = WdLineSpaceExactly;
                                    botSpacer.Format.LineSpacing = 2f;
                                    botSpacer.Range.Font.Size = 2f;
                                }
                                catch { }
                            }

                            dynamic newTbl = doc.Tables.Add(doc.Range(pe, pe), 1, 3);
                            NormalizeEquationTableFormatting(doc, newTbl);

                            // Copy native OMath losslessly into Cell(1, 2)
                            dynamic c2 = newTbl.Cell(1, 2);
                            dynamic c2R = c2.Range;
                            c2R.Collapse(WdCollapseStart);
                            c2R.FormattedText = srcOmRange.FormattedText;
                            c2.VerticalAlignment = WdCellAlignVerticalCenter;
                            c2.Range.ParagraphFormat.Alignment = WdAlignCenter;
                            try
                            {
                                if (Convert.ToInt32(c2.Range.OMaths.Count) >= 1)
                                {
                                    c2.Range.OMaths[1].Type = WdOMathDisplay;
                                }
                            }
                            catch { }

                            // Write right-aligned number + preserved bookmark into Cell(1, 3)
                            dynamic c3 = newTbl.Cell(1, 3);
                            c3.VerticalAlignment = WdCellAlignVerticalCenter;
                            c3.Range.ParagraphFormat.Alignment = WdAlignRight;
                            dynamic rNum = c3.Range;
                            rNum.Collapse(WdCollapseStart);
                            int newLblStart = Convert.ToInt32(rNum.Start);
                            rNum.Text = newLabel;
                            rNum.Font.NameAscii = "Times New Roman";
                            rNum.Font.NameOther = "Times New Roman";
                            rNum.Font.NameFarEast = "宋体";
                            rNum.Font.Size = 10.5f;
                            EnsureBookmarkOnRange(doc, bmName, doc.Range(newLblStart, newLblStart + newLabel.Length));

                            // Remove original standalone paragraph (keeping a 2pt spacer if preceded by a table)
                            bool hasTableAbove = false;
                            if (ps > 0)
                            {
                                try { hasTableAbove = IsRangeInTableFast(doc.Range(ps - 1, ps - 1)); } catch { }
                            }
                            if (hasTableAbove)
                            {
                                if (pe - 1 > ps) doc.Range(ps, pe - 1).Delete();
                                try
                                {
                                    dynamic topSpacer = doc.Range(ps, ps + 1).Paragraphs[1];
                                    topSpacer.Format.SpaceBefore = 0f;
                                    topSpacer.Format.SpaceAfter = 0f;
                                    topSpacer.Format.LineSpacingRule = WdLineSpaceExactly;
                                    topSpacer.Format.LineSpacing = 2f;
                                    topSpacer.Range.Font.Size = 2f;
                                }
                                catch { }
                            }
                            else
                            {
                                doc.Range(ps, pe).Delete();
                            }

                            count++;
                            continue;
                        }
                    }

                    // Existing table equation or inline equation or normalizeFormat==false
                    dynamic lblRange = doc.Range(item.LabelStart, item.LabelEnd);
                    lblRange.Text = newLabel;
                    int newEnd = item.LabelStart + newLabel.Length;
                    EnsureBookmarkOnRange(doc, bmName, doc.Range(item.LabelStart, newEnd));

                    if (normalizeFormat && inTable[i])
                    {
                        try
                        {
                            dynamic eqTbl = doc.Range(item.LabelStart, item.LabelStart).Tables[1];
                            NormalizeEquationTableFormatting(doc, eqTbl);
                            dynamic numR = doc.Range(item.LabelStart, newEnd);
                            numR.Font.NameAscii = "Times New Roman";
                            numR.Font.NameOther = "Times New Roman";
                            numR.Font.NameFarEast = "宋体";
                            numR.Font.Size = 10.5f;
                        }
                        catch { }
                    }
                    count++;
                }
                catch { }
            }

            UpdateRefFieldsInternal(doc);
            return count;
        }

        public void InsertCitationAndSyncBibliography(int citeIndex, List<ReferenceItem> allItems, string style, bool track)
        {
            if (allItems == null || citeIndex < 1 || citeIndex > allItems.Count)
            {
                throw new InvalidOperationException("参考文献索引超出范围。");
            }
            ExecuteUndoable("插入参考文献交叉引用", track, true, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                int citePos = Convert.ToInt32(sel.Start);
                int selEnd = Convert.ToInt32(sel.End);
                if (selEnd > citePos)
                {
                    string selTxt = Convert.ToString(sel.Text) ?? "";
                    if (selTxt.EndsWith("\r")) selEnd = Math.Max(citePos, selEnd - 1);
                    if (selEnd > citePos) doc.Range(citePos, selEnd).Delete();
                }

                // Sync bibliography FIRST so target bookmark exists before inserting the REF field
                SyncBibliographyInternal(doc, allItems, style);

                string key = string.IsNullOrEmpty(allItems[citeIndex - 1].Id) ? citeIndex.ToString() : allItems[citeIndex - 1].Id;
                string bmName = MakeSafeBookmarkName("Bib", key);
                int maxPos = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                int safePos = Math.Max(0, Math.Min(citePos, maxPos));
                InsertRefFieldAtRange(doc, doc.Range(safePos, safePos), bmName, true);

                UpdateRefFieldsInternal(doc);
            });
        }

        public void SyncBibliography(List<ReferenceItem> allItems, string style, bool track)
        {
            ExecuteUndoable("更新文末参考文献", track, true, delegate(dynamic doc)
            {
                SyncBibliographyInternal(doc, allItems, style);
                UpdateRefFieldsInternal(doc);
            });
        }

        private int FindBibliographyHeadingEnd(dynamic doc)
        {
            string[] candidates = new string[] { "参考文献", "参 考 文 献", "References" };
            int bestStart = -1;
            int bestEnd = -1;
            foreach (string key in candidates)
            {
                try
                {
                    int docEnd = Convert.ToInt32(doc.Content.End);
                    dynamic findRange = doc.Range(0, docEnd);
                    dynamic f = findRange.Find;
                    f.ClearFormatting();
                    f.Text = key;
                    f.Forward = false;
                    f.Wrap = 0; // wdFindStop
                    f.MatchCase = false;
                    f.MatchWholeWord = false;
                    while ((bool)f.Execute())
                    {
                        dynamic paraRange = findRange.Paragraphs[1].Range;
                        string pt = (Convert.ToString(paraRange.Text) ?? "").Replace("\r", "").Trim();
                        if (string.Equals(pt, key, StringComparison.OrdinalIgnoreCase))
                        {
                            int s = Convert.ToInt32(paraRange.Start);
                            if (s > bestStart)
                            {
                                bestStart = s;
                                bestEnd = Convert.ToInt32(paraRange.End);
                            }
                            break;
                        }
                        if (Convert.ToInt32(findRange.Start) <= 0) break;
                        findRange.Collapse(WdCollapseStart);
                    }
                }
                catch { }
            }
            return bestEnd;
        }

        public string GetActiveDocumentKey()
        {
            try
            {
                if (!HasActiveDocument()) return "";
                return Convert.ToString(_app.ActiveDocument.FullName) ?? "";
            }
            catch
            {
                return "";
            }
        }

        private void FindBibliographyRange(dynamic doc, out int refHeadingEnd, out int refSectionEnd)
        {
            refHeadingEnd = FindBibliographyHeadingEnd(doc);
            if (refHeadingEnd <= 0)
            {
                refSectionEnd = -1;
                return;
            }
            int docEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
            refSectionEnd = docEnd;
            if (refHeadingEnd >= docEnd) return;

            try
            {
                foreach (dynamic p in doc.Range(refHeadingEnd, docEnd).Paragraphs)
                {
                    try
                    {
                        dynamic pr = p.Range;
                        string raw = Convert.ToString(pr.Text) ?? "";
                        if (raw.IndexOf('\a') >= 0) continue;
                        string t = raw.Replace("\r", "").Trim();
                        if (t.Length == 0) continue;
                        int ol = 10;
                        try { ol = Convert.ToInt32(p.OutlineLevel); } catch { }
                        if (ol == 1 || Regex.IsMatch(t, @"^(?:致\s*谢|附\s*录|Appendix|Acknowledgements?|后\s*记)\b", RegexOptions.IgnoreCase))
                        {
                            refSectionEnd = Convert.ToInt32(pr.Start);
                            break;
                        }
                    }
                    catch { }
                }
            }
            catch { }
        }

        public List<ReferenceItem> ScanDocumentBibliography()
        {
            List<ReferenceItem> result = new List<ReferenceItem>();
            if (!HasActiveDocument()) return result;
            dynamic doc = _app.ActiveDocument;

            int refHeadingEnd;
            int refSectionEnd;
            FindBibliographyRange(doc, out refHeadingEnd, out refSectionEnd);
            if (refHeadingEnd <= 0 || refSectionEnd <= refHeadingEnd) return result;

            // Preserve existing _WCRef_Bib_<id> bookmarks so cross-references stay linked
            Dictionary<int, string> bmByParaStart = new Dictionary<int, string>();
            bool prevShowHidden = false;
            bool changedShowHidden = false;
            try
            {
                prevShowHidden = (bool)doc.Bookmarks.ShowHidden;
                if (!prevShowHidden)
                {
                    doc.Bookmarks.ShowHidden = true;
                    changedShowHidden = true;
                }
                foreach (dynamic bm in doc.Bookmarks)
                {
                    try
                    {
                        string bn = Convert.ToString(bm.Name) ?? "";
                        if (!bn.StartsWith("_WCRef_Bib_")) continue;
                        dynamic br = bm.Range;
                        int bStart = Convert.ToInt32(br.Start);
                        if (bStart < refHeadingEnd || bStart >= refSectionEnd) continue;
                        int pStart = Convert.ToInt32(br.Paragraphs[1].Range.Start);
                        string id = bn.Substring("_WCRef_Bib_".Length);
                        if (id.Length > 0 && !bmByParaStart.ContainsKey(pStart))
                        {
                            bmByParaStart[pStart] = id;
                        }
                    }
                    catch { }
                }
            }
            catch { }
            finally
            {
                if (changedShowHidden)
                {
                    try { doc.Bookmarks.ShowHidden = prevShowHidden; } catch { }
                }
            }

            try
            {
                foreach (dynamic p in doc.Range(refHeadingEnd, refSectionEnd).Paragraphs)
                {
                    if (result.Count >= 500) break;
                    try
                    {
                        dynamic pr = p.Range;
                        if (IsRangeInTableFast(pr)) continue;
                        string raw = (Convert.ToString(pr.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                        if (raw.Length < 4) continue;

                        string cleaned = Regex.Replace(raw, @"^\s*(?:\[\d+\]|[（(]\d+[）)]|\d+[\.、])\s*", "").Trim();
                        if (cleaned.Length < 4) continue;

                        ReferenceItem item = new ReferenceItem();
                        item.RawText = cleaned;
                        item.Title = cleaned;

                        int pStart = Convert.ToInt32(pr.Start);
                        string existingId;
                        if (bmByParaStart.TryGetValue(pStart, out existingId))
                        {
                            item.Id = existingId;
                        }

                        Match dm = Regex.Match(cleaned, @"10\.\d{4,9}/[^\s,;；，。]+");
                        if (dm.Success)
                        {
                            item.Doi = dm.Value.TrimEnd('.', '。', ')', '）');
                        }
                        result.Add(item);
                    }
                    catch { }
                }
            }
            catch { }
            return result;
        }

        // ============================================================
        // Fake Citation Detection & Interactive Cross-Reference Conversion
        // ============================================================

        private static readonly Regex FakeBibRegex = new Regex(@"^\[(\d{1,3}(?:\s*[-–—~]\s*\d{1,3})?(?:\s*[,，]\s*\d{1,3}(?:\s*[-–—~]\s*\d{1,3})?)*)\]$");

        public static bool ParseFakeBibCitationSpec(string raw, out List<int> numbers, out bool isRangeGroup)
        {
            numbers = new List<int>();
            isRangeGroup = false;
            if (string.IsNullOrEmpty(raw)) return false;
            string trimmed = raw.Trim();
            Match m = FakeBibRegex.Match(trimmed);
            if (!m.Success) return false;

            string inner = m.Groups[1].Value;
            string[] parts = inner.Split(new char[] { ',', '，' });
            if (parts.Length == 1)
            {
                string p = parts[0].Trim();
                Match rm = Regex.Match(p, @"^(\d{1,3})\s*[-–—~]\s*(\d{1,3})$");
                if (rm.Success)
                {
                    int a;
                    int b;
                    if (!int.TryParse(rm.Groups[1].Value, out a) || !int.TryParse(rm.Groups[2].Value, out b)) return false;
                    if (a < 1 || b < 1 || b <= a) return false;
                    numbers.Add(a);
                    numbers.Add(b);
                    isRangeGroup = true;
                    return true;
                }
                int single;
                if (!int.TryParse(p, out single) || single < 1 || single > 999) return false;
                numbers.Add(single);
                return true;
            }

            // Comma-separated list (possibly containing ranges like [1,3-5])
            for (int i = 0; i < parts.Length; i++)
            {
                string p = parts[i].Trim();
                Match rm = Regex.Match(p, @"^(\d{1,3})\s*[-–—~]\s*(\d{1,3})$");
                if (rm.Success)
                {
                    int a;
                    int b;
                    if (!int.TryParse(rm.Groups[1].Value, out a) || !int.TryParse(rm.Groups[2].Value, out b)) return false;
                    if (a < 1 || b < 1 || b <= a || (b - a) > 50) return false;
                    for (int k = a; k <= b; k++) numbers.Add(k);
                }
                else
                {
                    int val;
                    if (!int.TryParse(p, out val) || val < 1 || val > 999) return false;
                    numbers.Add(val);
                }
            }
            return numbers.Count > 0;
        }

        private static bool IsPosInSpans(int pos, List<int[]> spans)
        {
            for (int i = 0; i < spans.Count; i++)
            {
                if (pos >= spans[i][0] && pos <= spans[i][1]) return true;
            }
            return false;
        }

        private void CollectExcludedSpans(dynamic doc, out List<int[]> fieldAndTocSpans, out int bibHeadingEnd, out int bibSectionEnd)
        {
            fieldAndTocSpans = new List<int[]>();
            try
            {
                int fc = Math.Min((int)doc.Fields.Count, 2000);
                for (int i = 1; i <= fc; i++)
                {
                    try
                    {
                        dynamic f = doc.Fields[i];
                        int cs = Math.Max(0, Convert.ToInt32(f.Code.Start) - 1);
                        int re = Convert.ToInt32(f.Result.End);
                        if (re < cs) re = cs;
                        fieldAndTocSpans.Add(new int[] { cs, re });
                    }
                    catch { }
                }
            }
            catch { }

            try
            {
                int tc = (int)doc.TablesOfContents.Count;
                for (int i = 1; i <= tc; i++)
                {
                    try
                    {
                        dynamic tr = doc.TablesOfContents[i].Range;
                        fieldAndTocSpans.Add(new int[] { Convert.ToInt32(tr.Start), Convert.ToInt32(tr.End) });
                    }
                    catch { }
                }
            }
            catch { }

            FindBibliographyRange(doc, out bibHeadingEnd, out bibSectionEnd);
        }

        private Dictionary<int, KeyValuePair<int, string>> BuildBibliographyMap(dynamic doc, int bibHeadingEnd, int bibSectionEnd, List<ReferenceItem> refPool)
        {
            Dictionary<int, KeyValuePair<int, string>> map = new Dictionary<int, KeyValuePair<int, string>>();
            if (bibHeadingEnd > 0 && bibSectionEnd > bibHeadingEnd)
            {
                int autoIdx = 1;
                try
                {
                    foreach (dynamic p in doc.Range(bibHeadingEnd, bibSectionEnd).Paragraphs)
                    {
                        try
                        {
                            dynamic pr = p.Range;
                            if (IsRangeInTableFast(pr)) continue;
                            string raw = (Convert.ToString(pr.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                            if (raw.Length < 4) continue;
                            int num = autoIdx;
                            Match m = Regex.Match(raw, @"^\s*\[(\d{1,3})\]");
                            if (m.Success)
                            {
                                int parsed;
                                if (int.TryParse(m.Groups[1].Value, out parsed)) num = parsed;
                            }
                            string preview = raw.Length > 52 ? raw.Substring(0, 52) + "…" : raw;
                            if (!map.ContainsKey(num))
                            {
                                map[num] = new KeyValuePair<int, string>(Convert.ToInt32(pr.Start), preview);
                            }
                            autoIdx++;
                        }
                        catch { }
                    }
                }
                catch { }
            }
            else if (refPool != null && refPool.Count > 0)
            {
                for (int i = 0; i < refPool.Count; i++)
                {
                    string t = string.IsNullOrEmpty(refPool[i].Title) ? refPool[i].RawText : refPool[i].Title;
                    string preview = "[" + (i + 1) + "] " + (t ?? "");
                    if (preview.Length > 52) preview = preview.Substring(0, 52) + "…";
                    map[i + 1] = new KeyValuePair<int, string>(-1, preview);
                }
            }
            return map;
        }

        private string BuildContextSnippet(dynamic doc, int s, int e, int docEnd)
        {
            try
            {
                int ctxStart = Math.Max(0, s - 16);
                int ctxEnd = Math.Min(Math.Max(0, docEnd - 1), e + 16);
                string t = Convert.ToString(doc.Range(ctxStart, ctxEnd).Text) ?? "";
                t = t.Replace("\r", " ").Replace("\n", " ").Replace("\a", " ").Replace("\u200B", "");
                t = Regex.Replace(t, @"\s+", " ").Trim();
                return (ctxStart > 0 ? "…" : "") + t + (ctxEnd < docEnd - 1 ? "…" : "");
            }
            catch
            {
                return "";
            }
        }

        public bool TryGetSelectionBounds(out int selStart, out int selEnd)
        {
            selStart = 0;
            selEnd = 0;
            if (!HasActiveDocument()) return false;
            try
            {
                dynamic sel = _app.Selection;
                selStart = Convert.ToInt32(sel.Start);
                selEnd = Convert.ToInt32(sel.End);
                return true;
            }
            catch
            {
                return false;
            }
        }

        public List<FakeCitationItem> ScanFakeCitations(List<ReferenceItem> refPool)
        {
            if (!HasActiveDocument()) return new List<FakeCitationItem>();
            return ScanFakeCitationsInternal(_app.ActiveDocument, refPool, null, null);
        }

        private List<FakeCitationItem> ScanFakeCitationsInternal(
            dynamic doc,
            List<ReferenceItem> refPool,
            List<DocumentObjectItem> preScannedCaptions,
            List<DocumentObjectItem> preScannedEqs)
        {
            List<FakeCitationItem> items = new List<FakeCitationItem>();
            int docEnd = Math.Max(0, Convert.ToInt32(doc.Content.End));
            if (docEnd <= 1) return items;

            List<int[]> excludedSpans;
            int bibHeadingEnd;
            int bibSectionEnd;
            CollectExcludedSpans(doc, out excludedSpans, out bibHeadingEnd, out bibSectionEnd);

            // Exclude bibliography heading + body
            int bibHeadingStart = bibHeadingEnd;
            if (bibHeadingEnd > 0)
            {
                try { bibHeadingStart = Convert.ToInt32(doc.Range(Math.Max(0, bibHeadingEnd - 2), Math.Max(0, bibHeadingEnd - 2)).Paragraphs[1].Range.Start); }
                catch { bibHeadingStart = bibHeadingEnd; }
            }

            Dictionary<int, KeyValuePair<int, string>> bibMap = BuildBibliographyMap(doc, bibHeadingEnd, bibSectionEnd, refPool);

            // Reuse pre-scanned captions when available (eliminates duplicate full-doc COM scans!)
            List<DocumentObjectItem> figTbls = preScannedCaptions != null ? preScannedCaptions : ScanDocumentFiguresAndTables();
            Dictionary<string, DocumentObjectItem> figMap = new Dictionary<string, DocumentObjectItem>();
            Dictionary<string, DocumentObjectItem> tblMap = new Dictionary<string, DocumentObjectItem>();
            List<int[]> figCapSpans = new List<int[]>();
            List<int[]> tblCapSpans = new List<int[]>();
            for (int i = 0; i < figTbls.Count; i++)
            {
                DocumentObjectItem obj = figTbls[i];
                if (obj.Kind != "figure" && obj.Kind != "table") continue;
                string key = NormalizeObjectNumberKey(obj.Label ?? "");
                try
                {
                    dynamic pr = GetParagraphAtRangeStart(doc, obj.RangeStart).Range;
                    int[] sp = new int[] { Convert.ToInt32(pr.Start), Convert.ToInt32(pr.End) };
                    if (obj.Kind == "figure")
                    {
                        figCapSpans.Add(sp);
                        if (key.Length > 0 && !figMap.ContainsKey(key)) figMap[key] = obj;
                    }
                    else
                    {
                        tblCapSpans.Add(sp);
                        if (key.Length > 0 && !tblMap.ContainsKey(key)) tblMap[key] = obj;
                    }
                }
                catch { }
            }

            // Reuse pre-scanned equations when available
            List<DocumentObjectItem> eqs = preScannedEqs != null ? preScannedEqs : ScanDocumentEquationsInternal(doc);
            Dictionary<string, DocumentObjectItem> eqMap = new Dictionary<string, DocumentObjectItem>();
            List<int[]> eqSpans = new List<int[]>();
            for (int i = 0; i < eqs.Count; i++)
            {
                DocumentObjectItem obj = eqs[i];
                if (obj.LabelStart < 0) continue;
                string key = NormalizeObjectNumberKey(obj.Label ?? "");
                if (key.Length > 0 && !eqMap.ContainsKey(key)) eqMap[key] = obj;
                try
                {
                    dynamic pr = doc.Range(obj.LabelStart, obj.LabelStart).Paragraphs[1].Range;
                    eqSpans.Add(new int[] { Convert.ToInt32(pr.Start), Convert.ToInt32(pr.End) });
                }
                catch { }
            }

            // Pass A: Fake bibliography citations [1], [2,3], [1-3]
            try
            {
                dynamic fr = doc.Range(0, docEnd);
                dynamic f = fr.Find;
                f.ClearFormatting();
                f.Text = "[";
                f.Forward = true;
                f.Wrap = 0;
                int guard = 0;
                while (items.Count < 300 && guard++ < 2000 && (bool)f.Execute())
                {
                    int s = Convert.ToInt32(fr.Start);
                    if (bibHeadingStart > 0 && s >= bibHeadingStart && s <= bibSectionEnd)
                    {
                        fr.Collapse(WdCollapseEnd);
                        continue;
                    }
                    if (!IsPosInSpans(s, excludedSpans))
                    {
                        int peekEnd = Math.Min(docEnd - 1, s + 24);
                        string peek = Convert.ToString(doc.Range(s, peekEnd).Text) ?? "";
                        int closeIdx = peek.IndexOf(']');
                        if (closeIdx > 1)
                        {
                            string candidate = peek.Substring(0, closeIdx + 1);
                            List<int> nums;
                            bool isRange;
                            if (ParseFakeBibCitationSpec(candidate, out nums, out isRange))
                            {
                                int e = s + candidate.Length;
                                FakeCitationItem it = new FakeCitationItem();
                                it.Kind = "bib";
                                it.RawText = candidate;
                                it.RangeStart = s;
                                it.RangeEnd = e;
                                it.TargetNumbers = nums;
                                it.IsRangeGroup = isRange;
                                it.ContextPreview = BuildContextSnippet(doc, s, e, docEnd);

                                bool allFound = nums.Count > 0;
                                List<string> previews = new List<string>();
                                List<int> missingNums = new List<int>();
                                int firstTargetStart = -1;
                                for (int k = 0; k < nums.Count; k++)
                                {
                                    KeyValuePair<int, string> entry;
                                    if (bibMap.TryGetValue(nums[k], out entry))
                                    {
                                        if (firstTargetStart < 0 && entry.Key >= 0) firstTargetStart = entry.Key;
                                        if (previews.Count < 2) previews.Add(entry.Value);
                                    }
                                    else
                                    {
                                        allFound = false;
                                        missingNums.Add(nums[k]);
                                    }
                                }
                                it.CanConvert = allFound;
                                if (allFound)
                                {
                                    it.TargetRangeStart = firstTargetStart;
                                    it.TargetRangeEnd = -1;
                                    it.TargetPreview = string.Join("；", previews.ToArray()) + (nums.Count > 2 ? " …" : "");
                                }
                                else
                                {
                                    it.TargetPreview = "未在文献列表或文献池中找到 [" + string.Join(",", missingNums.ConvertAll(delegate(int n) { return n.ToString(); }).ToArray()) + "]";
                                }
                                items.Add(it);
                            }
                        }
                    }
                    fr.Collapse(WdCollapseEnd);
                }
            }
            catch { }

            // Pass B: Fake figure references (图1, 图 4-1, 图 4-1(a), 图 A-1, 图 2.3.1, etc.)
            ScanFakeCaptionRefsInternal(doc, docEnd, "图", "figure", FigRefPattern, excludedSpans, figCapSpans, bibHeadingStart, bibSectionEnd, figMap, items);

            // Pass C: Fake table references (表1, 表 3.2, 表 4-1, 表 A-1, etc.)
            ScanFakeCaptionRefsInternal(doc, docEnd, "表", "table", TblRefPattern, excludedSpans, tblCapSpans, bibHeadingStart, bibSectionEnd, tblMap, items);

            // Pass D: Fake equation references (式(4-1), 公式 4-2, 方程(A-1), Eq.(4-1), etc.)
            ScanFakeEquationRefsInternal(doc, docEnd, "式", excludedSpans, eqSpans, bibHeadingStart, bibSectionEnd, eqMap, items);
            ScanFakeEquationRefsInternal(doc, docEnd, "方程", excludedSpans, eqSpans, bibHeadingStart, bibSectionEnd, eqMap, items);
            ScanFakeEquationRefsInternal(doc, docEnd, "Eq", excludedSpans, eqSpans, bibHeadingStart, bibSectionEnd, eqMap, items);

            items.Sort(delegate(FakeCitationItem a, FakeCitationItem b) { return a.RangeStart.CompareTo(b.RangeStart); });
            List<FakeCitationItem> dedup = new List<FakeCitationItem>();
            for (int i = 0; i < items.Count; i++)
            {
                if (dedup.Count > 0 && items[i].RangeStart < dedup[dedup.Count - 1].RangeEnd) continue;
                dedup.Add(items[i]);
            }
            return dedup;
        }

        private void ScanFakeEquationRefsInternal(
            dynamic doc,
            int docEnd,
            string keyword,
            List<int[]> excludedSpans,
            List<int[]> eqSpans,
            int bibHeadingStart,
            int bibSectionEnd,
            Dictionary<string, DocumentObjectItem> eqMap,
            List<FakeCitationItem> items)
        {
            try
            {
                dynamic fr = doc.Range(0, docEnd);
                dynamic f = fr.Find;
                f.ClearFormatting();
                f.Text = keyword;
                f.Forward = true;
                f.Wrap = 0;
                int guard = 0;
                while (items.Count < 300 && guard++ < 2000 && (bool)f.Execute())
                {
                    int s = Convert.ToInt32(fr.Start);
                    if ((bibHeadingStart > 0 && s >= bibHeadingStart && s <= bibSectionEnd) ||
                        IsPosInSpans(s, excludedSpans) ||
                        IsPosInSpans(s, eqSpans))
                    {
                        fr.Collapse(WdCollapseEnd);
                        continue;
                    }
                    int peekEnd = Math.Min(docEnd - 1, s + 24);
                    string peek = Convert.ToString(doc.Range(s, peekEnd).Text) ?? "";
                    string prevChar = "";
                    bool hasGong = false;
                    if (s > 0)
                    {
                        try
                        {
                            prevChar = Convert.ToString(doc.Range(s - 1, s).Text) ?? "";
                            if (keyword == "式" && prevChar == "公") hasGong = true;
                        }
                        catch { }
                    }

                    string rawMatch;
                    string numText;
                    string eqPrefix;
                    if (ExtractEquationFakeRef(peek, hasGong, prevChar, out rawMatch, out numText, out eqPrefix))
                    {
                        int fullStart = hasGong ? (s - 1) : s;
                        int fullEnd = fullStart + rawMatch.Length;
                        DocumentObjectItem targetEq;
                        string matchedKey;
                        bool matchedViaSub;
                        bool ok = TryResolveTargetObject(numText, eqMap, out targetEq, out matchedKey, out matchedViaSub);

                        FakeCitationItem it = new FakeCitationItem();
                        it.Kind = "equation";
                        it.RawText = rawMatch;
                        it.EqPrefix = eqPrefix;
                        it.TargetKey = ok ? matchedKey : NormalizeObjectNumberKey(numText);
                        it.RangeStart = fullStart;
                        it.RangeEnd = fullEnd;
                        it.ContextPreview = BuildContextSnippet(doc, fullStart, fullEnd, docEnd);
                        it.CanConvert = ok;
                        if (ok)
                        {
                            it.TargetRangeStart = targetEq.RangeStart;
                            it.TargetRangeEnd = (targetEq.LabelEnd > targetEq.RangeStart) ? targetEq.LabelEnd : -1;
                        }
                        it.TargetPreview = ok
                            ? targetEq.FullText
                            : ("未在文档中找到对应编号公式 (" + NormalizeObjectNumberKey(numText) + ")");
                        items.Add(it);
                    }
                    fr.Collapse(WdCollapseEnd);
                }
            }
            catch { }
        }

        private void ScanFakeCaptionRefsInternal(
            dynamic doc,
            int docEnd,
            string findText,
            string kind,
            string pattern,
            List<int[]> excludedSpans,
            List<int[]> captionParaSpans,
            int bibHeadingStart,
            int bibSectionEnd,
            Dictionary<string, DocumentObjectItem> targetMap,
            List<FakeCitationItem> items)
        {
            try
            {
                dynamic fr = doc.Range(0, docEnd);
                dynamic f = fr.Find;
                f.ClearFormatting();
                f.Text = findText;
                f.Forward = true;
                f.Wrap = 0;
                int guard = 0;
                while (items.Count < 300 && guard++ < 2000 && (bool)f.Execute())
                {
                    int s = Convert.ToInt32(fr.Start);
                    if ((bibHeadingStart > 0 && s >= bibHeadingStart && s <= bibSectionEnd) ||
                        IsPosInSpans(s, excludedSpans) ||
                        IsPosInSpans(s, captionParaSpans))
                    {
                        fr.Collapse(WdCollapseEnd);
                        continue;
                    }
                    int peekEnd = Math.Min(docEnd - 1, s + 22);
                    string peek = Convert.ToString(doc.Range(s, peekEnd).Text) ?? "";
                    Match m = Regex.Match(peek, pattern);
                    if (m.Success)
                    {
                        string matchedFull = m.Groups[1].Value;
                        string rawNum = m.Groups[2].Value;
                        string normNum = NormalizeObjectNumberKey(rawNum);

                        DocumentObjectItem targetObj;
                        string matchedKey;
                        bool matchedViaSub;
                        bool ok = TryResolveTargetObject(rawNum, targetMap, out targetObj, out matchedKey, out matchedViaSub);

                        // If matched subfigure (e.g. body says 图 4-1(a) but caption is 图 4-1),
                        // only replace base 图 4-1 so (a) remains intact right after the live REF field!
                        string rawToReplace = matchedFull;
                        if (ok && matchedViaSub)
                        {
                            Match baseTrim = Regex.Match(matchedFull, @"^(.*?\d)\s*(?:[（(][a-zA-Z][）)]|[a-z])$");
                            if (baseTrim.Success)
                            {
                                rawToReplace = baseTrim.Groups[1].Value;
                            }
                        }

                        int e = s + rawToReplace.Length;
                        FakeCitationItem it = new FakeCitationItem();
                        it.Kind = kind;
                        it.RawText = rawToReplace;
                        it.TargetKey = ok ? matchedKey : normNum;
                        it.RangeStart = s;
                        it.RangeEnd = e;
                        it.ContextPreview = BuildContextSnippet(doc, s, e, docEnd);
                        it.CanConvert = ok;
                        if (ok)
                        {
                            it.TargetRangeStart = targetObj.RangeStart;
                            it.TargetRangeEnd = -1;
                        }
                        it.TargetPreview = ok
                            ? targetObj.FullText
                            : ("未在文档中找到「" + findText + " " + normNum + "」题注");
                        items.Add(it);
                    }
                    fr.Collapse(WdCollapseEnd);
                }
            }
            catch { }
        }

        public void HighlightRange(int rangeStart, int rangeEnd)
        {
            if (!HasActiveDocument()) return;
            dynamic doc = _app.ActiveDocument;
            int maxPos = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
            int s = Math.Max(0, Math.Min(rangeStart, maxPos));
            int e = Math.Max(s, Math.Min(rangeEnd, maxPos));
            dynamic r = doc.Range(s, e);
            r.Select();
            try { _app.ActiveWindow.ScrollIntoView(r, true); } catch { }
        }

        public void JumpToTargetRange(int targetRangeStart, int targetRangeEnd)
        {
            if (!HasActiveDocument() || targetRangeStart < 0) return;
            dynamic doc = _app.ActiveDocument;
            int maxPos = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
            int s = Math.Max(0, Math.Min(targetRangeStart, maxPos));
            dynamic r;
            if (targetRangeEnd > targetRangeStart)
            {
                int e = Math.Max(s, Math.Min(targetRangeEnd, maxPos));
                r = doc.Range(s, e);
            }
            else
            {
                r = GetParagraphAtRangeStart(doc, s).Range;
            }
            r.Select();
            try { _app.ActiveWindow.ScrollIntoView(r, true); } catch { }
        }

        private string EnsureBibEntryBookmarkByNumber(dynamic doc, int num, List<ReferenceItem> refPool, string refStyle)
        {
            int bibHeadingEnd;
            int bibSectionEnd;
            FindBibliographyRange(doc, out bibHeadingEnd, out bibSectionEnd);

            if (bibHeadingEnd > 0 && bibSectionEnd > bibHeadingEnd)
            {
                // First check for existing _WCRef_Bib_* bookmark on matching numbered line
                int targetParaStart = -1;
                int targetPrefixLen = 0;
                int autoIdx = 1;
                foreach (dynamic p in doc.Range(bibHeadingEnd, bibSectionEnd).Paragraphs)
                {
                    try
                    {
                        dynamic pr = p.Range;
                        if (IsRangeInTableFast(pr)) continue;
                        string raw = (Convert.ToString(pr.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                        if (raw.Length < 4) continue;
                        int curNum = autoIdx;
                        int pLen = 0;
                        Match m = Regex.Match(raw, @"^\s*(\[(\d{1,3})\])");
                        if (m.Success)
                        {
                            int parsed;
                            if (int.TryParse(m.Groups[2].Value, out parsed)) curNum = parsed;
                            pLen = m.Groups[1].Length;
                        }
                        if (curNum == num)
                        {
                            targetParaStart = Convert.ToInt32(pr.Start);
                            targetPrefixLen = pLen > 0 ? pLen : Math.Min(3, raw.Length);
                            break;
                        }
                        autoIdx++;
                    }
                    catch { }
                }

                if (targetParaStart >= 0)
                {
                    bool prevShowHidden = false;
                    bool changedShowHidden = false;
                    try
                    {
                        prevShowHidden = (bool)doc.Bookmarks.ShowHidden;
                        if (!prevShowHidden) { doc.Bookmarks.ShowHidden = true; changedShowHidden = true; }
                        foreach (dynamic bm in doc.Bookmarks)
                        {
                            try
                            {
                                string bn = Convert.ToString(bm.Name) ?? "";
                                if (!bn.StartsWith("_WCRef_Bib_")) continue;
                                dynamic br = bm.Range;
                                if (Convert.ToInt32(br.Paragraphs[1].Range.Start) == targetParaStart)
                                {
                                    return bn;
                                }
                            }
                            catch { }
                        }
                    }
                    catch { }
                    finally
                    {
                        if (changedShowHidden) { try { doc.Bookmarks.ShowHidden = prevShowHidden; } catch { } }
                    }

                    string bmName = MakeSafeBookmarkName("Bib", "Doc_" + num);
                    EnsureBookmarkOnRange(doc, bmName, doc.Range(targetParaStart, targetParaStart + targetPrefixLen));
                    return bmName;
                }
            }
            else if (refPool != null && num >= 1 && num <= refPool.Count)
            {
                SyncBibliographyInternal(doc, refPool, refStyle);
                string key = string.IsNullOrEmpty(refPool[num - 1].Id) ? num.ToString() : refPool[num - 1].Id;
                return MakeSafeBookmarkName("Bib", key);
            }

            throw new InvalidOperationException("未找到参考文献条目 [" + num + "]。");
        }

        private void ConvertFakeCitationCore(dynamic doc, FakeCitationItem item, List<ReferenceItem> refPool, string refStyle)
        {
            string currentText = Convert.ToString(doc.Range(item.RangeStart, item.RangeEnd).Text) ?? "";
            if (currentText != item.RawText)
            {
                throw new InvalidOperationException("该位置文本已变化，请点击「重新扫描」。");
            }

            if (item.Kind == "bib")
            {
                List<string> bmNames = new List<string>();
                for (int i = 0; i < item.TargetNumbers.Count; i++)
                {
                    bmNames.Add(EnsureBibEntryBookmarkByNumber(doc, item.TargetNumbers[i], refPool, refStyle));
                }

                doc.Range(item.RangeStart, item.RangeEnd).Delete();
                int insPos = item.RangeStart;
                if (item.IsRangeGroup && bmNames.Count == 2)
                {
                    InsertRefFieldAtRange(doc, doc.Range(insPos, insPos), bmNames[0], true);
                    insPos = Convert.ToInt32(_app.Selection.Start);
                    dynamic dashR = doc.Range(insPos, insPos);
                    dashR.Text = "–";
                    dashR.Font.Superscript = -1;
                    dashR.Font.NameAscii = "Times New Roman";
                    insPos = Convert.ToInt32(dashR.End);
                    InsertRefFieldAtRange(doc, doc.Range(insPos, insPos), bmNames[1], true);
                }
                else
                {
                    for (int i = 0; i < bmNames.Count; i++)
                    {
                        InsertRefFieldAtRange(doc, doc.Range(insPos, insPos), bmNames[i], true);
                        insPos = Convert.ToInt32(_app.Selection.Start);
                    }
                }
            }
            else if (item.Kind == "figure" || item.Kind == "table")
            {
                bool isFig = (item.Kind == "figure");
                string prefix = isFig ? "Fig" : "Tbl";
                string leadPattern = isFig ? FigLeadPattern : TblLeadPattern;
                List<DocumentObjectItem> all = ScanDocumentFiguresAndTables();
                DocumentObjectItem target = null;
                for (int i = 0; i < all.Count; i++)
                {
                    if (all[i].Kind != item.Kind) continue;
                    string k = NormalizeObjectNumberKey(all[i].Label ?? "");
                    if (k == item.TargetKey) { target = all[i]; break; }
                }
                if (target == null) throw new InvalidOperationException("未找到目标题注「" + item.TargetKey + "」。");

                dynamic pr = GetParagraphAtRangeStart(doc, target.RangeStart).Range;
                string pTxt = Convert.ToString(pr.Text) ?? "";
                Match m = Regex.Match(pTxt, leadPattern);
                if (!m.Success) throw new InvalidOperationException("未识别到目标题注前缀。");

                int pStart = Convert.ToInt32(pr.Start);
                int lblStart = pStart + m.Groups[1].Index;
                int lblEnd = lblStart + m.Groups[1].Length;
                string numKey = NormalizeObjectNumberKey(m.Groups[2].Value);
                string bmName = ResolveCaptionBookmarkName(doc, prefix, numKey, lblStart, lblEnd);
                EnsureBookmarkOnRange(doc, bmName, doc.Range(lblStart, lblEnd));

                doc.Range(item.RangeStart, item.RangeEnd).Delete();
                InsertRefFieldAtRange(doc, doc.Range(item.RangeStart, item.RangeStart), bmName, false);
            }
            else if (item.Kind == "equation")
            {
                List<DocumentObjectItem> eqs = ScanDocumentEquationsInternal(doc);
                DocumentObjectItem targetEq = null;
                for (int i = 0; i < eqs.Count; i++)
                {
                    if (eqs[i].LabelStart < 0) continue;
                    string k = NormalizeObjectNumberKey(eqs[i].Label ?? "");
                    if (k == item.TargetKey) { targetEq = eqs[i]; break; }
                }
                if (targetEq == null) throw new InvalidOperationException("未找到目标编号公式 (" + item.TargetKey + ")。");

                string bmName = ResolveCaptionBookmarkName(doc, "Eq", item.TargetKey, targetEq.LabelStart, targetEq.LabelEnd);
                EnsureBookmarkOnRange(doc, bmName, doc.Range(targetEq.LabelStart, targetEq.LabelEnd));

                string eqPrefix = string.IsNullOrEmpty(item.EqPrefix) ? "式" : item.EqPrefix;
                dynamic targetR = doc.Range(item.RangeStart, item.RangeEnd);
                // Atomic replace avoids Word Smart Cut & Paste trimming a preceding space before punctuation (e.g. " 及 Eq.(4-1)。")
                targetR.Text = eqPrefix;
                int refPos = Convert.ToInt32(targetR.End);
                InsertRefFieldAtRange(doc, doc.Range(refPos, refPos), bmName, false);
            }
        }

        public static void InferAuditSelectionMeta(
            string selectedText,
            string defaultKind,
            out string kind,
            out string numberCore,
            out string eqPrefix,
            out List<int> bibNums,
            out bool isBibRange)
        {
            kind = string.IsNullOrEmpty(defaultKind) ? "figure" : defaultKind;
            numberCore = "";
            eqPrefix = "式";
            bibNums = new List<int>();
            isBibRange = false;

            if (string.IsNullOrEmpty(selectedText)) return;
            string t = selectedText.Replace("\r", "").Replace("\a", "").Trim();
            if (t.Length == 0) return;

            List<int> parsedBib;
            bool parsedRange;
            if (ParseFakeBibCitationSpec(t, out parsedBib, out parsedRange))
            {
                kind = "bib";
                numberCore = t;
                bibNums = parsedBib;
                isBibRange = parsedRange;
                eqPrefix = "";
                return;
            }

            Match mf = Regex.Match(t, FigRefPattern);
            if (mf.Success && mf.Length == t.Length)
            {
                kind = "figure";
                numberCore = NormalizeObjectNumberKey(mf.Groups[2].Value);
                eqPrefix = "";
                return;
            }

            Match mt = Regex.Match(t, TblRefPattern);
            if (mt.Success && mt.Length == t.Length)
            {
                kind = "table";
                numberCore = NormalizeObjectNumberKey(mt.Groups[2].Value);
                eqPrefix = "";
                return;
            }

            string eqRaw;
            string eqNum;
            string eqPre;
            bool hasGong = t.StartsWith("公式");
            string probe = hasGong ? t.Substring(1) : t;
            if (ExtractEquationFakeRef(probe, hasGong, hasGong ? "公" : "", out eqRaw, out eqNum, out eqPre) && eqRaw == t)
            {
                kind = "equation";
                numberCore = NormalizeObjectNumberKey(eqNum);
                eqPrefix = eqPre;
                return;
            }

            Match me = EqNumberExactRegex.Match(t);
            if (me.Success)
            {
                kind = "equation";
                numberCore = NormalizeObjectNumberKey(me.Groups[2].Value);
                eqPrefix = "";
                return;
            }

            // Fallback: custom label or bare number — preserve defaultKind
            numberCore = NormalizeObjectNumberKey(t);
            if (kind != "equation") eqPrefix = "";
        }

        private bool GetCleanSelectionRange(dynamic doc, out int cleanStart, out int cleanEnd, out string cleanText)
        {
            cleanStart = 0;
            cleanEnd = 0;
            cleanText = "";
            dynamic sel = _app.Selection;
            int s = Convert.ToInt32(sel.Start);
            int e = Convert.ToInt32(sel.End);
            if (e <= s) return false;

            string raw = Convert.ToString(doc.Range(s, e).Text) ?? "";
            int lead = 0;
            while (lead < raw.Length && (raw[lead] == ' ' || raw[lead] == '\t' || raw[lead] == '\r' || raw[lead] == '\n' || raw[lead] == '\a' || raw[lead] == '\u00A0' || raw[lead] == '\u3000')) lead++;
            int trail = 0;
            while (trail < raw.Length - lead)
            {
                char ch = raw[raw.Length - 1 - trail];
                if (ch == ' ' || ch == '\t' || ch == '\r' || ch == '\n' || ch == '\a' || ch == '\u00A0' || ch == '\u3000') trail++;
                else break;
            }
            cleanStart = s + lead;
            cleanEnd = e - trail;
            if (cleanEnd <= cleanStart) return false;
            cleanText = raw.Substring(lead, raw.Length - lead - trail);
            return true;
        }

        public CitationAuditItem CaptureSelectionAsAuditItem(string role, List<ReferenceItem> refPool)
        {
            if (!HasActiveDocument()) throw new InvalidOperationException("请先打开 Word 文档。");
            dynamic doc = _app.ActiveDocument;
            int docEnd = Math.Max(0, Convert.ToInt32(doc.Content.End));

            int cleanStart;
            int cleanEnd;
            string rawText;
            if (!GetCleanSelectionRange(doc, out cleanStart, out cleanEnd, out rawText))
            {
                if (role == "target")
                {
                    // Auto-detect label prefix from current paragraph if user placed cursor inside caption
                    dynamic pr = _app.Selection.Paragraphs[1].Range;
                    int ps = Convert.ToInt32(pr.Start);
                    string pRaw = Convert.ToString(pr.Text) ?? "";
                    Match mFig = Regex.Match(pRaw, FigLeadPattern);
                    Match mTbl = Regex.Match(pRaw, TblLeadPattern);
                    Match mEq = EqNumberRegex.Match(pRaw);
                    Match m = mFig.Success ? mFig : (mTbl.Success ? mTbl : mEq);
                    if (m.Success)
                    {
                        cleanStart = ps + m.Groups[1].Index;
                        cleanEnd = cleanStart + m.Groups[1].Length;
                        rawText = m.Groups[1].Value;
                    }
                    else
                    {
                        throw new InvalidOperationException("请先在 Word 中用鼠标框选要作为「被引用对象」的标号文字（例如 表 6-5、图 3-2 或 (1-1)）。");
                    }
                }
                else
                {
                    throw new InvalidOperationException("请先在 Word 中用鼠标框选要作为「正文引用」的文字（例如 表 6-5、式(1) 或 [3]）。");
                }
            }

            string kind;
            string numCore;
            string eqPrefix;
            List<int> bibNums;
            bool isBibRange;
            InferAuditSelectionMeta(rawText, "figure", out kind, out numCore, out eqPrefix, out bibNums, out isBibRange);

            string fullPara = "";
            int pStart = -1;
            int pEnd = -1;
            try
            {
                dynamic pr = doc.Range(cleanStart, cleanStart).Paragraphs[1].Range;
                pStart = Convert.ToInt32(pr.Start);
                pEnd = Convert.ToInt32(pr.End);
                fullPara = (Convert.ToString(pr.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
            }
            catch { }

            CitationAuditItem it = new CitationAuditItem();
            it.Kind = kind;
            it.DetectedRole = role;
            it.ConfirmedRole = role;
            it.IsUserConfirmed = true;
            it.IsManual = true;
            it.IsSuspicious = false;
            it.SuspiciousReason = "";
            it.RawText = rawText;
            it.OriginalNumber = numCore;
            it.ConfirmedNumber = numCore;
            it.EqPrefix = eqPrefix;
            it.TargetNumbers = bibNums;
            it.IsRangeGroup = isBibRange;
            it.RangeStart = cleanStart;
            it.RangeEnd = cleanEnd;
            it.LabelStart = cleanStart;
            it.LabelEnd = cleanEnd;
            it.ParaStart = pStart;
            it.ParaEnd = pEnd;
            it.ContextPreview = BuildContextSnippet(doc, cleanStart, cleanEnd, docEnd);
            it.FullParagraphText = fullPara.Length > 0 ? fullPara : it.ContextPreview;
            it.CanConvert = true;
            return it;
        }

        public void ReplaceAuditItemFromSelection(CitationAuditItem item)
        {
            if (item == null) throw new InvalidOperationException("条目无效。");
            if (!HasActiveDocument()) throw new InvalidOperationException("请先打开 Word 文档。");
            dynamic doc = _app.ActiveDocument;
            int docEnd = Math.Max(0, Convert.ToInt32(doc.Content.End));

            int cleanStart;
            int cleanEnd;
            string rawText;
            if (!GetCleanSelectionRange(doc, out cleanStart, out cleanEnd, out rawText))
            {
                throw new InvalidOperationException("请先在 Word 中用鼠标框选新的正确文字，再点击「改选区」。");
            }

            string kind;
            string numCore;
            string eqPrefix;
            List<int> bibNums;
            bool isBibRange;
            InferAuditSelectionMeta(rawText, item.Kind, out kind, out numCore, out eqPrefix, out bibNums, out isBibRange);

            string fullPara = "";
            int pStart = -1;
            int pEnd = -1;
            try
            {
                dynamic pr = doc.Range(cleanStart, cleanStart).Paragraphs[1].Range;
                pStart = Convert.ToInt32(pr.Start);
                pEnd = Convert.ToInt32(pr.End);
                fullPara = (Convert.ToString(pr.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
            }
            catch { }

            item.Kind = kind;
            item.RawText = rawText;
            item.OriginalNumber = numCore;
            item.ConfirmedNumber = numCore;
            item.EqPrefix = eqPrefix;
            item.TargetNumbers = bibNums;
            item.IsRangeGroup = isBibRange;
            item.RangeStart = cleanStart;
            item.RangeEnd = cleanEnd;
            item.LabelStart = cleanStart;
            item.LabelEnd = cleanEnd;
            item.ParaStart = pStart;
            item.ParaEnd = pEnd;
            item.ContextPreview = BuildContextSnippet(doc, cleanStart, cleanEnd, docEnd);
            item.FullParagraphText = fullPara.Length > 0 ? fullPara : item.ContextPreview;
            item.IsUserConfirmed = true;
            item.IsSuspicious = false;
            item.SuspiciousReason = "";
            item.IsApplied = false;
        }

        private void FillParaBounds(dynamic doc, CitationAuditItem it)
        {
            try
            {
                dynamic pr = doc.Range(it.RangeStart, it.RangeStart).Paragraphs[1].Range;
                it.ParaStart = Convert.ToInt32(pr.Start);
                it.ParaEnd = Convert.ToInt32(pr.End);
            }
            catch { }
        }

        public List<CitationAuditItem> ScanCitationAudit(List<ReferenceItem> refPool)
        {
            List<CitationAuditItem> result = new List<CitationAuditItem>();
            if (!HasActiveDocument()) return result;
            dynamic doc = _app.ActiveDocument;

            // 1. Classified figure & table captions (single scan, reused for fake-citation pass!)
            List<CitationAuditItem> ambCaps;
            List<DocumentObjectItem> confirmedCaps = ScanClassifiedCaptionsInternal(doc, "all", out ambCaps);
            for (int i = 0; i < ambCaps.Count; i++)
            {
                ambCaps[i].IsUserConfirmed = false;
                FillParaBounds(doc, ambCaps[i]);
                result.Add(ambCaps[i]);
            }
            for (int i = 0; i < confirmedCaps.Count; i++)
            {
                DocumentObjectItem c = confirmedCaps[i];
                string numKey = NormalizeObjectNumberKey(c.Label ?? "");
                CitationAuditItem it = new CitationAuditItem();
                it.Kind = c.Kind;
                it.DetectedRole = "target";
                it.ConfirmedRole = "target";
                it.IsUserConfirmed = false;
                it.IsSuspicious = false;
                it.RawText = c.Label;
                it.OriginalNumber = numKey;
                it.ConfirmedNumber = numKey;
                it.FullParagraphText = c.FullText;
                it.ContextPreview = (c.FullText ?? "").Length > 72 ? c.FullText.Substring(0, 72) + "…" : (c.FullText ?? "");
                it.RangeStart = c.LabelStart;
                it.RangeEnd = c.LabelEnd;
                it.LabelStart = c.LabelStart;
                it.LabelEnd = c.LabelEnd;
                it.CanConvert = true;
                FillParaBounds(doc, it);
                result.Add(it);
            }

            // 2. Numbered equations (single scan, reused for fake-citation pass!)
            List<DocumentObjectItem> eqs = ScanDocumentEquationsInternal(doc);
            for (int i = 0; i < eqs.Count; i++)
            {
                if (eqs[i].LabelStart < 0 || eqs[i].LabelEnd <= eqs[i].LabelStart) continue;
                string numKey = NormalizeObjectNumberKey(eqs[i].Label ?? "");
                CitationAuditItem it = new CitationAuditItem();
                it.Kind = "equation";
                it.DetectedRole = "target";
                it.ConfirmedRole = "target";
                it.IsUserConfirmed = false;
                it.IsSuspicious = false;
                it.RawText = eqs[i].Label;
                it.OriginalNumber = numKey;
                it.ConfirmedNumber = numKey;
                it.FullParagraphText = eqs[i].FullText;
                it.ContextPreview = eqs[i].FullText;
                it.RangeStart = eqs[i].LabelStart;
                it.RangeEnd = eqs[i].LabelEnd;
                it.LabelStart = eqs[i].LabelStart;
                it.LabelEnd = eqs[i].LabelEnd;
                it.CanConvert = true;
                FillParaBounds(doc, it);
                result.Add(it);
            }

            // 3. Body fake citations (reuses confirmedCaps & eqs — ZERO duplicate full-doc scans!)
            List<FakeCitationItem> fakes = ScanFakeCitationsInternal(doc, refPool, confirmedCaps, eqs);
            for (int i = 0; i < fakes.Count; i++)
            {
                FakeCitationItem fc = fakes[i];
                int pStart = -1;
                int pEnd = -1;
                bool startsPara = false;
                try
                {
                    dynamic pr = doc.Range(fc.RangeStart, fc.RangeStart).Paragraphs[1].Range;
                    pStart = Convert.ToInt32(pr.Start);
                    pEnd = Convert.ToInt32(pr.End);
                    string before = (Convert.ToString(doc.Range(pStart, fc.RangeStart).Text) ?? "").Trim();
                    if (before.Length == 0 && (fc.Kind == "figure" || fc.Kind == "table")) startsPara = true;
                }
                catch { }

                CitationAuditItem it = new CitationAuditItem();
                it.Kind = fc.Kind;
                it.DetectedRole = "citation";
                it.ConfirmedRole = "citation";
                it.IsUserConfirmed = false;
                it.IsSuspicious = (!fc.CanConvert || startsPara);
                if (!fc.CanConvert) it.SuspiciousReason = "未找到匹配目标编号，请核对标号、切换身份或框选正确文字";
                else if (startsPara) it.SuspiciousReason = "位于段落开头，已初判为正文引用，请确认";
                it.RawText = fc.RawText;
                it.OriginalNumber = fc.Kind == "bib" ? fc.RawText : NormalizeObjectNumberKey(fc.TargetKey);
                it.ConfirmedNumber = it.OriginalNumber;
                it.ContextPreview = fc.ContextPreview;
                it.FullParagraphText = fc.ContextPreview;
                it.RangeStart = fc.RangeStart;
                it.RangeEnd = fc.RangeEnd;
                it.LabelStart = fc.RangeStart;
                it.LabelEnd = fc.RangeEnd;
                it.ParaStart = pStart;
                it.ParaEnd = pEnd;
                it.TargetRangeStart = fc.TargetRangeStart;
                it.TargetRangeEnd = fc.TargetRangeEnd;
                it.TargetPreview = fc.TargetPreview;
                it.EqPrefix = fc.EqPrefix;
                it.TargetNumbers = new List<int>(fc.TargetNumbers);
                it.IsRangeGroup = fc.IsRangeGroup;
                it.CanConvert = fc.CanConvert;
                result.Add(it);
            }

            result.Sort(delegate(CitationAuditItem a, CitationAuditItem b)
            {
                if (a.IsSuspicious != b.IsSuspicious) return a.IsSuspicious ? -1 : 1;
                return a.RangeStart.CompareTo(b.RangeStart);
            });
            return result;
        }

        public int ApplyCitationAudit(List<CitationAuditItem> items, List<ReferenceItem> refPool, string refStyle, bool track)
        {
            if (items == null || items.Count == 0) return 0;
            int applied = 0;

            ExecuteUndoable("应用已确认的编号与引用", track, true, delegate(dynamic doc)
            {
                List<CitationAuditItem> targetEdits = new List<CitationAuditItem>();
                List<CitationAuditItem> ignoreTargets = new List<CitationAuditItem>();
                List<CitationAuditItem> citationsToConvert = new List<CitationAuditItem>();

                // STRICT CONFIRMATION GATE: Only process items explicitly confirmed by the user!
                for (int i = 0; i < items.Count; i++)
                {
                    CitationAuditItem it = items[i];
                    if (it == null || it.IsApplied || !it.IsUserConfirmed) continue;
                    if (it.ConfirmedRole == "ignore")
                    {
                        if (it.LabelStart >= 0 && it.LabelEnd > it.LabelStart)
                        {
                            ignoreTargets.Add(it);
                        }
                    }
                    else if (it.ConfirmedRole == "target")
                    {
                        if (it.LabelStart >= 0 && it.LabelEnd > it.LabelStart)
                        {
                            targetEdits.Add(it);
                        }
                    }
                    else if (it.ConfirmedRole == "citation")
                    {
                        citationsToConvert.Add(it);
                    }
                }

                if (ignoreTargets.Count == 0 && targetEdits.Count == 0 && citationsToConvert.Count == 0) return;

                List<int[]> deltas = new List<int[]>(); // [editStart, deltaLen]
                Dictionary<string, string> directTargetBookmarks = new Dictionary<string, string>(); // "kind:KEY" -> bmName

                // Phase 1A: Mark ignored non-captions with persistent hidden bookmark
                for (int i = 0; i < ignoreTargets.Count; i++)
                {
                    try
                    {
                        CitationAuditItem ig = ignoreTargets[i];
                        string bn = "_WCIgnoreCap_" + ig.LabelStart;
                        EnsureBookmarkOnRange(doc, bn, doc.Range(ig.LabelStart, ig.LabelEnd));
                        ig.IsApplied = true;
                        applied++;
                    }
                    catch { }
                }

                // Phase 1B: Confirm / rename target labels in descending order so earlier offsets stay valid
                targetEdits.Sort(delegate(CitationAuditItem a, CitationAuditItem b)
                {
                    return b.LabelStart.CompareTo(a.LabelStart);
                });
                for (int i = 0; i < targetEdits.Count; i++)
                {
                    CitationAuditItem tg = targetEdits[i];
                    try
                    {
                        string bmPrefix = tg.Kind == "figure" ? "Fig" : (tg.Kind == "table" ? "Tbl" : "Eq");
                        string numKey = NormalizeObjectNumberKey(string.IsNullOrEmpty(tg.ConfirmedNumber) ? tg.OriginalNumber : tg.ConfirmedNumber);
                        if (numKey.Length == 0) numKey = tg.OriginalNumber;

                        int lblS = tg.LabelStart;
                        int lblE = tg.LabelEnd;
                        if (numKey != tg.OriginalNumber)
                        {
                            string newLabelText = tg.Kind == "figure" ? ("图 " + numKey)
                                : (tg.Kind == "table" ? ("表 " + numKey) : ("(" + numKey + ")"));
                            int oldLen = lblE - lblS;
                            doc.Range(lblS, lblE).Text = newLabelText;
                            lblE = lblS + newLabelText.Length;
                            int diff = newLabelText.Length - oldLen;
                            if (diff != 0) deltas.Add(new int[] { lblS, diff });
                            tg.OriginalNumber = numKey;
                            tg.LabelEnd = lblE;
                            tg.RangeEnd = lblE;
                            tg.RawText = newLabelText;
                        }

                        string bmName = ResolveCaptionBookmarkName(doc, bmPrefix, numKey, lblS, lblE);
                        EnsureBookmarkOnRange(doc, bmName, doc.Range(lblS, lblE));
                        tg.LinkedBookmarkName = bmName;
                        if (numKey.Length > 0)
                        {
                            string mapKey = tg.Kind + ":" + numKey;
                            if (!directTargetBookmarks.ContainsKey(mapKey))
                            {
                                directTargetBookmarks[mapKey] = bmName;
                            }
                        }
                        tg.IsApplied = true;
                        applied++;
                    }
                    catch { }
                }

                // Phase 2: Convert confirmed citations in descending RangeStart order
                citationsToConvert.Sort(delegate(CitationAuditItem a, CitationAuditItem b)
                {
                    return b.RangeStart.CompareTo(a.RangeStart);
                });
                for (int i = 0; i < citationsToConvert.Count; i++)
                {
                    CitationAuditItem ct = citationsToConvert[i];
                    try
                    {
                        int shift = 0;
                        for (int d = 0; d < deltas.Count; d++)
                        {
                            if (deltas[d][0] < ct.RangeStart) shift += deltas[d][1];
                        }
                        int cs = ct.RangeStart + shift;
                        int ce = ct.RangeEnd + shift;

                        if (ct.Kind == "bib")
                        {
                            FakeCitationItem fc = new FakeCitationItem();
                            fc.Kind = "bib";
                            fc.RawText = ct.RawText;
                            fc.RangeStart = cs;
                            fc.RangeEnd = ce;
                            fc.IsRangeGroup = ct.IsRangeGroup;
                            fc.TargetNumbers = new List<int>(ct.TargetNumbers ?? new List<int>());
                            List<int> parsedNums;
                            bool isRg;
                            if (ParseFakeBibCitationSpec(ct.ConfirmedNumber, out parsedNums, out isRg))
                            {
                                fc.TargetNumbers = parsedNums;
                                fc.IsRangeGroup = isRg;
                            }
                            if (fc.TargetNumbers.Count == 0) continue;
                            ConvertFakeCitationCore(doc, fc, refPool, refStyle);
                            ct.IsApplied = true;
                            applied++;
                            continue;
                        }

                        string targetKey = NormalizeObjectNumberKey(string.IsNullOrEmpty(ct.ConfirmedNumber) ? ct.OriginalNumber : ct.ConfirmedNumber);
                        if (targetKey.Length == 0) continue;

                        // Check direct target bookmark map first (supports manually captured/renamed targets!)
                        string bmName = "";
                        Dictionary<string, string> kindMap = new Dictionary<string, string>();
                        string kindPrefix = ct.Kind + ":";
                        foreach (KeyValuePair<string, string> kv in directTargetBookmarks)
                        {
                            if (kv.Key.StartsWith(kindPrefix))
                            {
                                kindMap[kv.Key.Substring(kindPrefix.Length)] = kv.Value;
                            }
                        }
                        string resolvedBm;
                        string resolvedKey;
                        bool viaSub;
                        if (TryResolveTargetObject(targetKey, kindMap, out resolvedBm, out resolvedKey, out viaSub))
                        {
                            bmName = resolvedBm;
                        }

                        if (!string.IsNullOrEmpty(bmName))
                        {
                            if (ct.Kind == "equation")
                            {
                                string eqPrefix = ct.EqPrefix ?? "";
                                if (eqPrefix.Length == 0)
                                {
                                    doc.Range(cs, ce).Delete();
                                    InsertRefFieldAtRange(doc, doc.Range(cs, cs), bmName, false);
                                }
                                else
                                {
                                    dynamic targetR = doc.Range(cs, ce);
                                    targetR.Text = eqPrefix;
                                    int refPos = Convert.ToInt32(targetR.End);
                                    InsertRefFieldAtRange(doc, doc.Range(refPos, refPos), bmName, false);
                                }
                            }
                            else
                            {
                                dynamic targetR = doc.Range(cs, ce);
                                targetR.Text = "";
                                InsertRefFieldAtRange(doc, doc.Range(cs, cs), bmName, false);
                            }
                            ct.IsApplied = true;
                            applied++;
                        }
                        else
                        {
                            FakeCitationItem fc = new FakeCitationItem();
                            fc.Kind = ct.Kind;
                            fc.RawText = ct.RawText;
                            fc.RangeStart = cs;
                            fc.RangeEnd = ce;
                            fc.TargetKey = targetKey;
                            fc.EqPrefix = string.IsNullOrEmpty(ct.EqPrefix) ? "式" : ct.EqPrefix;
                            ConvertFakeCitationCore(doc, fc, refPool, refStyle);
                            ct.IsApplied = true;
                            applied++;
                        }
                    }
                    catch { }
                }

                UpdateRefFieldsInternal(doc);
            });
            return applied;
        }

        public int ConvertFakeCitationItem(FakeCitationItem item, List<ReferenceItem> refPool, string refStyle, bool track)
        {
            if (item == null) throw new InvalidOperationException("未选择伪引用条目。");
            int delta = 0;
            ExecuteUndoable("转换伪引用 " + item.RawText, track, delegate(dynamic doc)
            {
                int beforeEnd = Convert.ToInt32(doc.Content.End);
                ConvertFakeCitationCore(doc, item, refPool, refStyle);
                UpdateRefFieldsInternal(doc);
                int afterEnd = Convert.ToInt32(doc.Content.End);
                delta = afterEnd - beforeEnd;
            });
            return delta;
        }

        public int ConvertFakeCitationsBatch(List<FakeCitationItem> items, List<ReferenceItem> refPool, string refStyle, bool track)
        {
            if (items == null || items.Count == 0) return 0;
            List<FakeCitationItem> todo = new List<FakeCitationItem>();
            for (int i = 0; i < items.Count; i++)
            {
                if (items[i] != null && items[i].CanConvert && !items[i].IsConverted && !items[i].IsIgnored)
                {
                    todo.Add(items[i]);
                }
            }
            if (todo.Count == 0) return 0;

            // Process strictly right-to-left so earlier offsets stay untouched
            todo.Sort(delegate(FakeCitationItem a, FakeCitationItem b) { return b.RangeStart.CompareTo(a.RangeStart); });

            int count = 0;
            ExecuteUndoable("批量转换伪引用", track, true, delegate(dynamic doc)
            {
                for (int i = 0; i < todo.Count; i++)
                {
                    ConvertFakeCitationCore(doc, todo[i], refPool, refStyle);
                    count++;
                }
                UpdateRefFieldsInternal(doc);
            });
            return count;
        }

        private void SyncBibliographyInternal(dynamic doc, List<ReferenceItem> allItems, string style)
        {
            if (allItems == null || allItems.Count == 0) return;
            int refHeadingEnd;
            int refSectionEnd;
            FindBibliographyRange(doc, out refHeadingEnd, out refSectionEnd);

            bool hasSectionAfter = false;
            int insertCursor = -1;

            if (refHeadingEnd > 0)
            {
                int docEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                hasSectionAfter = (refSectionEnd < docEnd);
                if (refSectionEnd > refHeadingEnd)
                {
                    doc.Range(refHeadingEnd, refSectionEnd).Delete();
                }
                insertCursor = refHeadingEnd;
            }
            else
            {
                int endPos = Convert.ToInt32(doc.Content.End) - 1;
                dynamic endR = doc.Range(endPos, endPos);
                endR.InsertParagraphAfter();
                int headPos = Convert.ToInt32(doc.Content.End) - 1;
                endR = doc.Range(headPos, headPos);
                endR.Text = "参考文献";
                endR.Font.NameFarEast = "黑体";
                endR.Font.NameAscii = "Times New Roman";
                endR.Font.Size = 15f;
                endR.Font.Bold = -1;
                endR.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                endR.ParagraphFormat.SpaceBefore = 12f;
                endR.ParagraphFormat.SpaceAfter = 6f;
                endR.ParagraphFormat.Alignment = WdAlignLeft;
                insertCursor = Convert.ToInt32(doc.Content.End) - 1;
            }

            for (int i = 0; i < allItems.Count; i++)
            {
                string mark = "[" + (i + 1) + "]";
                string line = mark + " " + ChineseTypography.FormatReference(allItems[i], style);
                int lineStart;
                int lineEnd;

                if (refHeadingEnd > 0 && hasSectionAfter)
                {
                    // Insert right before following section (e.g. 致谢/附录) without disturbing it
                    dynamic insR = doc.Range(insertCursor, insertCursor);
                    insR.Text = line + "\r";
                    lineStart = insertCursor;
                    lineEnd = Math.Max(lineStart, Convert.ToInt32(insR.End) - 1);
                    insertCursor = Convert.ToInt32(insR.End);
                }
                else if (refHeadingEnd > 0)
                {
                    // Existing bibliography at end of document
                    int curEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                    int target = Math.Min(insertCursor, curEnd);
                    dynamic insR = doc.Range(target, target);
                    insR.Text = (i < allItems.Count - 1) ? (line + "\r") : line;
                    lineStart = target;
                    lineEnd = (i < allItems.Count - 1) ? Math.Max(lineStart, Convert.ToInt32(insR.End) - 1) : Convert.ToInt32(insR.End);
                    insertCursor = Convert.ToInt32(insR.End);
                }
                else
                {
                    int insPos = Convert.ToInt32(doc.Content.End) - 1;
                    dynamic ins = doc.Range(insPos, insPos);
                    ins.InsertParagraphAfter();
                    lineStart = Convert.ToInt32(doc.Content.End) - 1;
                    dynamic lr = doc.Range(lineStart, lineStart);
                    lr.Text = line;
                    lineEnd = Convert.ToInt32(lr.End);
                }

                dynamic lineRange = doc.Range(lineStart, lineEnd);
                lineRange.Font.NameFarEast = "宋体";
                lineRange.Font.NameAscii = "Times New Roman";
                lineRange.Font.NameOther = "Times New Roman";
                lineRange.Font.Size = 10.5f;
                lineRange.Font.Bold = 0;
                lineRange.ParagraphFormat.CharacterUnitLeftIndent = 2.0f;
                lineRange.ParagraphFormat.CharacterUnitFirstLineIndent = -2.0f;
                lineRange.ParagraphFormat.Alignment = WdAlignJustify;
                lineRange.ParagraphFormat.LineSpacingRule = WdLineSpaceMultiple;
                lineRange.ParagraphFormat.LineSpacing = 15f; // 1.25x
                lineRange.ParagraphFormat.SpaceBefore = 0f;
                lineRange.ParagraphFormat.SpaceAfter = 2f;

                try
                {
                    string key = string.IsNullOrEmpty(allItems[i].Id) ? (i + 1).ToString() : allItems[i].Id;
                    string bmName = MakeSafeBookmarkName("Bib", key);
                    EnsureBookmarkOnRange(doc, bmName, doc.Range(lineStart, lineStart + mark.Length));
                }
                catch { }
            }
        }

        public int PromoteFakeHeadings(DocumentTemplate activeTpl, bool preserveFormat, bool track)
        {
            int promoted = 0;
            ExecuteUndoable("伪标题转正规标题样式", track, true, delegate(dynamic doc)
            {
                DocumentTemplate tpl = activeTpl ?? TemplateParser.GetBuiltInTemplates()[0];
                if (!preserveFormat)
                {
                    SyncBuiltinStyle(doc, WdStyleHeading1, tpl.Heading1);
                    SyncBuiltinStyle(doc, WdStyleHeading2, tpl.Heading2);
                    SyncBuiltinStyle(doc, WdStyleHeading3, tpl.Heading3);
                }

                int totalNonEmpty;
                List<string> lines = ExtractCleanNonTableLines(doc, out totalNonEmpty);
                List<KeyValuePair<int, string>> candidates = new List<KeyValuePair<int, string>>();
                for (int i = 0; i < lines.Count; i++)
                {
                    string t = lines[i];
                    if (t.Length > 100) continue;
                    int detected = ChineseTypography.DetectHeadingLevel(t);
                    if (detected > 0)
                    {
                        candidates.Add(new KeyValuePair<int, string>(detected >= 3 ? 3 : detected, t));
                    }
                }

                List<FoundParagraphInfo> found = LocateCandidateLinesFast(doc, candidates);
                for (int i = 0; i < found.Count; i++)
                {
                    try
                    {
                        ApplyHeadingLevelToParagraph(doc, found[i].Paragraph, found[i].Level, tpl, preserveFormat);
                        promoted++;
                    }
                    catch { }
                }

                RenumberDocumentHeadingsInternal(doc);
            });
            return promoted;
        }

        public void UpdateAllFieldsAndToc()
        {
            if (!HasActiveDocument()) throw new InvalidOperationException("当前没有打开的 Word 文档。");
            dynamic doc = _app.ActiveDocument;
            doc.Fields.Update();
            int tocCount = (int)doc.TablesOfContents.Count;
            for (int i = 1; i <= tocCount; i++)
            {
                try { doc.TablesOfContents[i].Update(); } catch { }
            }
        }

        private bool IsCoverInfoTable(dynamic tbl)
        {
            try
            {
                if (tbl == null) return false;
                try
                {
                    if (string.Equals(Convert.ToString(tbl.Title), "WordCraft_CoverInfo", StringComparison.OrdinalIgnoreCase))
                    {
                        return true;
                    }
                }
                catch { }
                if ((int)tbl.Columns.Count == 2 &&
                    Convert.ToInt32(tbl.Borders[WdBorderTop].LineStyle) == WdLineStyleNone &&
                    Convert.ToInt32(tbl.Borders[WdBorderLeft].LineStyle) == WdLineStyleNone &&
                    Convert.ToInt32(tbl.Cell(1, 2).Borders[WdBorderBottom].LineStyle) != WdLineStyleNone)
                {
                    return true;
                }
            }
            catch { }
            return false;
        }

        private void ApplyTocStylesInternal(dynamic doc, dynamic toc, TocTemplateSpec spec)
        {
            try { toc.RightAlignPageNumbers = spec.RightAlignPageNumbers; } catch { }
            try { toc.TabLeader = spec.LeaderStyle; } catch { }

            int[] tocConsts = new int[] { WdStyleTOC1, WdStyleTOC2, WdStyleTOC3 };
            string[] fonts = new string[] { spec.Level1FontEa, spec.Level2FontEa, spec.Level3FontEa };
            double[] sizes = new double[] { spec.Level1SizePt, spec.Level2SizePt, spec.Level3SizePt };
            bool[] bolds = new bool[] { spec.Level1Bold, false, false };

            for (int i = 0; i < 3; i++)
            {
                try
                {
                    dynamic st = doc.Styles[tocConsts[i]];
                    st.Font.NameFarEast = string.IsNullOrEmpty(fonts[i]) ? "宋体" : fonts[i];
                    st.Font.NameAscii = "Times New Roman";
                    st.Font.NameOther = "Times New Roman";
                    st.Font.Size = (float)Math.Max(8.0, sizes[i]);
                    st.Font.Bold = bolds[i] ? -1 : 0;
                    st.ParagraphFormat.LineSpacingRule = WdLineSpaceMultiple;
                    st.ParagraphFormat.LineSpacing = (float)(Math.Max(1.0, spec.LineSpacingMultiple) * 12.0);
                    st.ParagraphFormat.SpaceBefore = 2f;
                    st.ParagraphFormat.SpaceAfter = 2f;
                }
                catch { }
            }
            try { toc.Update(); } catch { }
        }

        public void InsertStyledTocAtCursor(TocTemplateSpec spec, bool track)
        {
            if (spec == null) spec = TemplateParser.GetBuiltInTocTemplates()[0];
            ExecuteUndoable("生成自动目录", track, true, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                sel.Collapse(WdCollapseStart);
                try
                {
                    dynamic curPara = sel.Paragraphs[1].Range;
                    string curTxt = (Convert.ToString(curPara.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                    if (curTxt.Length > 0)
                    {
                        int pStart = Convert.ToInt32(curPara.Start);
                        dynamic br = doc.Range(pStart, pStart);
                        br.InsertParagraphBefore();
                        sel.SetRange(pStart, pStart);
                    }
                }
                catch { }

                if (!string.IsNullOrEmpty(spec.TitleText))
                {
                    int tStart = Convert.ToInt32(sel.Start);
                    dynamic tr = doc.Range(tStart, tStart);
                    tr.Text = spec.TitleText;
                    tr = doc.Range(tStart, tStart + spec.TitleText.Length);
                    tr.Font.NameFarEast = string.IsNullOrEmpty(spec.TitleFontEa) ? "黑体" : spec.TitleFontEa;
                    tr.Font.NameAscii = string.IsNullOrEmpty(spec.TitleFontAscii) ? "Times New Roman" : spec.TitleFontAscii;
                    tr.Font.Size = (float)Math.Max(10.0, spec.TitleSizePt);
                    tr.Font.Bold = spec.TitleBold ? -1 : 0;
                    tr.ParagraphFormat.LeftIndent = 0f;
                    tr.ParagraphFormat.RightIndent = 0f;
                    tr.ParagraphFormat.FirstLineIndent = 0f;
                    tr.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                    tr.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                    tr.ParagraphFormat.Alignment = spec.TitleAlign;
                    tr.ParagraphFormat.SpaceBefore = 12f;
                    tr.ParagraphFormat.SpaceAfter = 12f;
                    try { tr.ParagraphFormat.OutlineLevel = 10; } catch { } // wdOutlineLevelBodyText

                    int tEnd = tStart + spec.TitleText.Length;
                    sel.SetRange(tEnd, tEnd);
                    sel.TypeParagraph();
                }

                int maxLvl = Math.Max(1, Math.Min(3, spec.MaxLevel));
                dynamic toc = doc.TablesOfContents.Add(sel.Range, true, 1, maxLvl);
                ApplyTocStylesInternal(doc, toc, spec);

                if (spec.InsertPageBreakAfter)
                {
                    try
                    {
                        int afterToc = Convert.ToInt32(toc.Range.End);
                        int curDocEnd = Math.Max(0, Convert.ToInt32(doc.Content.End) - 1);
                        if (afterToc > curDocEnd) afterToc = curDocEnd;
                        sel.SetRange(afterToc, afterToc);
                        sel.InsertBreak(WdPageBreak);
                    }
                    catch { }
                }
            });
        }

        public int UpdateExistingTocStyle(TocTemplateSpec spec, bool track)
        {
            if (spec == null) spec = TemplateParser.GetBuiltInTocTemplates()[0];
            int count = 0;
            ExecuteUndoable("更新目录样式", track, true, delegate(dynamic doc)
            {
                int total = (int)doc.TablesOfContents.Count;
                if (total == 0)
                {
                    throw new InvalidOperationException("当前文档尚未生成目录，请先点击「在光标处生成目录」。");
                }
                for (int i = 1; i <= total; i++)
                {
                    ApplyTocStylesInternal(doc, doc.TablesOfContents[i], spec);
                    count++;
                }
            });
            return count;
        }

        public double GetActivePrintableWidthCm()
        {
            if (!HasActiveDocument()) return 14.65;
            try
            {
                dynamic ps = _app.Selection.Sections[1].PageSetup;
                double wPt = Convert.ToDouble(ps.PageWidth) - Convert.ToDouble(ps.LeftMargin) - Convert.ToDouble(ps.RightMargin);
                double cm = PtToCm(wPt);
                if (cm >= 4.0 && cm <= 50.0) return cm;
            }
            catch { }
            return 14.65;
        }

        public bool ReadCurrentCoverBlockMetrics(out double leftCm, out double labelWidthCm, out double lineWidthCm, out int labelAlign, out double rowHeightCm)
        {
            leftCm = -1.0;
            labelWidthCm = 4.0;
            lineWidthCm = 6.5;
            labelAlign = WdAlignDistribute;
            rowHeightCm = 1.0;
            if (!HasActiveDocument()) return false;
            try
            {
                dynamic sel = _app.Selection;
                if (!IsRangeInTableFast(sel.Range)) return false;
                dynamic tbl = sel.Range.Tables[1];
                if (!IsCoverInfoTable(tbl) || (int)tbl.Columns.Count != 2) return false;

                double printableW = GetActivePrintableWidthCm();
                labelWidthCm = Math.Max(1.2, Math.Min(12.0, PtToCm(Convert.ToDouble(tbl.Columns[1].Width))));
                lineWidthCm = Math.Max(2.0, Math.Min(16.0, PtToCm(Convert.ToDouble(tbl.Columns[2].Width))));
                try
                {
                    int al = Convert.ToInt32(tbl.Cell(1, 1).Range.ParagraphFormat.Alignment);
                    if (al == WdAlignLeft || al == WdAlignRight || al == WdAlignDistribute) labelAlign = al;
                }
                catch { }
                try
                {
                    double rh = PtToCm(Convert.ToDouble(tbl.Rows[1].Height));
                    if (rh >= 0.5 && rh <= 4.0) rowHeightCm = rh;
                }
                catch { }
                try
                {
                    int rowAlign = Convert.ToInt32(tbl.Rows.Alignment);
                    if (rowAlign == WdAlignCenter)
                    {
                        leftCm = Math.Max(0.0, (printableW - labelWidthCm - lineWidthCm) / 2.0);
                    }
                    else
                    {
                        leftCm = Math.Max(0.0, PtToCm(Convert.ToDouble(tbl.Rows.LeftIndent)));
                    }
                }
                catch
                {
                    leftCm = Math.Max(0.0, (printableW - labelWidthCm - lineWidthCm) / 2.0);
                }
                return true;
            }
            catch
            {
                return false;
            }
        }

        public void InsertCoverInfoBlock(CoverBlockSpec spec, bool track)
        {
            if (spec == null || spec.Fields == null || spec.Fields.Count == 0)
            {
                throw new InvalidOperationException("请至少填写一行封面信息字段。");
            }
            ExecuteUndoable("插入封面信息栏", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                sel.Collapse(WdCollapseEnd);
                try
                {
                    dynamic curPara = sel.Paragraphs[1].Range;
                    string curTxt = (Convert.ToString(curPara.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                    if (curTxt.Length > 0)
                    {
                        int pEnd = Convert.ToInt32(curPara.End) - 1;
                        if (pEnd >= 0)
                        {
                            doc.Range(pEnd, pEnd).InsertParagraphAfter();
                            sel.SetRange(pEnd + 1, pEnd + 1);
                        }
                    }
                }
                catch { }

                int rows = spec.Fields.Count;
                dynamic tbl = doc.Tables.Add(sel.Range, rows, 2);
                try { tbl.Title = "WordCraft_CoverInfo"; } catch { }
                tbl.Borders.Enable = 0;
                tbl.AllowAutoFit = false;
                try
                {
                    if (spec.LeftOffsetCm >= 0.0)
                    {
                        tbl.Rows.Alignment = WdAlignLeft;
                        tbl.Rows.LeftIndent = (float)CmToPt(spec.LeftOffsetCm);
                    }
                    else
                    {
                        tbl.Rows.Alignment = WdAlignCenter;
                        tbl.Rows.LeftIndent = 0f;
                    }
                }
                catch { }

                int maxLabelLen = 2;
                for (int i = 0; i < rows; i++)
                {
                    int l = (spec.Fields[i].Key ?? "").Length;
                    if (l > maxLabelLen) maxLabelLen = l;
                }
                double col1Cm = spec.LabelWidthCm > 0.5
                    ? Math.Max(1.2, Math.Min(12.0, spec.LabelWidthCm))
                    : Math.Max(3.2, Math.Min(6.0, maxLabelLen * 0.68 + (spec.WithColon ? 0.6 : 0.3)));
                double col2Cm = Math.Max(2.0, Math.Min(16.0, spec.UnderlineWidthCm));

                try
                {
                    tbl.Columns[1].Width = (float)CmToPt(col1Cm);
                    tbl.Columns[2].Width = (float)CmToPt(col2Cm);
                }
                catch { }

                float rowPt = (float)CmToPt(Math.Max(0.6, Math.Min(3.0, spec.RowHeightCm)));
                try
                {
                    tbl.Range.Rows.HeightRule = 1; // wdRowHeightAtLeast
                    tbl.Range.Rows.Height = rowPt;
                }
                catch { }

                dynamic tr = tbl.Range;
                tr.Font.NameFarEast = string.IsNullOrEmpty(spec.FontEa) ? "宋体" : spec.FontEa;
                tr.Font.NameAscii = string.IsNullOrEmpty(spec.FontAscii) ? "Times New Roman" : spec.FontAscii;
                tr.Font.NameOther = tr.Font.NameAscii;
                tr.Font.Size = (float)Math.Max(9.0, spec.FontSizePt);
                tr.ParagraphFormat.LeftIndent = 0f;
                tr.ParagraphFormat.RightIndent = 0f;
                tr.ParagraphFormat.FirstLineIndent = 0f;
                tr.ParagraphFormat.CharacterUnitLeftIndent = 0f;
                tr.ParagraphFormat.CharacterUnitRightIndent = 0f;
                tr.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                tr.ParagraphFormat.SpaceBefore = 0f;
                tr.ParagraphFormat.SpaceAfter = 2f;
                tr.ParagraphFormat.LineSpacingRule = WdLineSpaceSingle;
                try { tr.Cells.VerticalAlignment = 3; } catch { } // wdCellAlignVerticalBottom

                for (int r = 0; r < rows; r++)
                {
                    string lbl = (spec.Fields[r].Key ?? "").Trim();
                    string val = (spec.Fields[r].Value ?? "").Trim();
                    dynamic c1 = tbl.Cell(r + 1, 1);
                    dynamic c2 = tbl.Cell(r + 1, 2);

                    c1.Range.Text = lbl + (spec.WithColon && lbl.Length > 0 ? "：" : "");
                    c1.Range.ParagraphFormat.Alignment = spec.LabelAlign;

                    c2.Range.Text = val;
                    c2.Range.ParagraphFormat.Alignment = spec.ValueCentered ? WdAlignCenter : WdAlignLeft;
                    dynamic bot = c2.Borders[WdBorderBottom];
                    bot.LineStyle = WdLineStyleSingle;
                    bot.LineWidth = WdLineWidth075pt;
                }

                try
                {
                    dynamic firstVal = tbl.Cell(1, 2).Range;
                    firstVal.Collapse(WdCollapseStart);
                    sel.SetRange(Convert.ToInt32(firstVal.Start), Convert.ToInt32(firstVal.Start));
                }
                catch { }
            });
        }

        public void UpdateCurrentCoverInfoBlock(CoverBlockSpec spec, bool track)
        {
            if (spec == null) return;
            ExecuteUndoable("更新封面信息栏", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                if (!IsRangeInTableFast(sel.Range))
                {
                    throw new InvalidOperationException("请先将光标放入已插入的封面信息栏表格中。");
                }
                dynamic tbl = sel.Range.Tables[1];
                if ((int)tbl.Columns.Count != 2)
                {
                    throw new InvalidOperationException("当前表格不是两列封面信息栏，请将光标放入封面信息栏表格内。");
                }

                tbl.AllowAutoFit = false;
                try
                {
                    if (spec.LeftOffsetCm >= 0.0)
                    {
                        tbl.Rows.Alignment = WdAlignLeft;
                        tbl.Rows.LeftIndent = (float)CmToPt(spec.LeftOffsetCm);
                    }
                    else
                    {
                        tbl.Rows.Alignment = WdAlignCenter;
                        tbl.Rows.LeftIndent = 0f;
                    }
                }
                catch { }

                try
                {
                    if (spec.LabelWidthCm > 0.5)
                    {
                        tbl.Columns[1].Width = (float)CmToPt(Math.Max(1.2, Math.Min(12.0, spec.LabelWidthCm)));
                    }
                    if (spec.UnderlineWidthCm > 0.5)
                    {
                        tbl.Columns[2].Width = (float)CmToPt(Math.Max(2.0, Math.Min(16.0, spec.UnderlineWidthCm)));
                    }
                }
                catch { }

                try
                {
                    float rowPt = (float)CmToPt(Math.Max(0.6, Math.Min(3.0, spec.RowHeightCm)));
                    tbl.Range.Rows.HeightRule = 1;
                    tbl.Range.Rows.Height = rowPt;
                }
                catch { }

                int rowCount = (int)tbl.Rows.Count;
                for (int r = 1; r <= rowCount; r++)
                {
                    try
                    {
                        tbl.Cell(r, 1).Range.ParagraphFormat.Alignment = spec.LabelAlign;
                        tbl.Cell(r, 2).Range.ParagraphFormat.Alignment = spec.ValueCentered ? WdAlignCenter : WdAlignLeft;
                    }
                    catch { }
                }
            });
        }

        public void InsertTabStopUnderlinesAtCursor(List<InlineTabSegment> segments, bool track)
        {
            InsertTabStopUnderlinesAtCursor(0.0, segments, track);
        }

        public void InsertTabStopUnderlinesAtCursor(double leftOffsetCm, List<InlineTabSegment> segments, bool track)
        {
            if (segments == null || segments.Count == 0)
            {
                throw new InvalidOperationException("请至少保留一个下划线区间。");
            }
            ExecuteUndoable("按标尺插入制表下划线", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                sel.Collapse(WdCollapseEnd);
                try
                {
                    dynamic curPara = sel.Paragraphs[1].Range;
                    string curTxt = (Convert.ToString(curPara.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                    if (curTxt.Length > 0)
                    {
                        int pEnd = Convert.ToInt32(curPara.End) - 1;
                        if (pEnd >= 0)
                        {
                            doc.Range(pEnd, pEnd).InsertParagraphAfter();
                            sel.SetRange(pEnd + 1, pEnd + 1);
                        }
                    }
                }
                catch { }

                dynamic pf = sel.ParagraphFormat;
                // Clear CharacterUnit* FIRST so Word does not retain a stale point-based FirstLineIndent (e.g. 22pt from Chinese Normal style)
                pf.CharacterUnitLeftIndent = 0f;
                pf.CharacterUnitRightIndent = 0f;
                pf.CharacterUnitFirstLineIndent = 0f;
                pf.LeftIndent = (float)CmToPt(Math.Max(0.0, Math.Min(30.0, leftOffsetCm)));
                pf.RightIndent = 0f;
                pf.FirstLineIndent = 0f;
                pf.Alignment = WdAlignLeft;
                pf.TabStops.ClearAll();

                for (int i = 0; i < segments.Count; i++)
                {
                    double cm = Math.Max(0.5, Math.Min(48.0, segments[i].EndCm));
                    pf.TabStops.Add((float)CmToPt(cm), WdTabAlignLeft, WdTabLeaderLines);
                }

                sel.Font.Underline = 0;
                for (int i = 0; i < segments.Count; i++)
                {
                    string prefix = segments[i].Prefix ?? "";
                    string suffix = segments[i].Suffix ?? "";
                    if (prefix.Length > 0) sel.TypeText(prefix);
                    sel.TypeText("\t");
                    if (suffix.Length > 0) sel.TypeText(suffix);
                }
            });
        }

        public void ApplyTabStopsToCurrentParagraph(List<InlineTabSegment> segments, bool track)
        {
            ApplyTabStopsToCurrentParagraph(0.0, segments, track);
        }

        public void ApplyTabStopsToCurrentParagraph(double leftOffsetCm, List<InlineTabSegment> segments, bool track)
        {
            if (segments == null || segments.Count == 0)
            {
                throw new InvalidOperationException("请至少保留一个下划线区间。");
            }
            ExecuteUndoable("更新当前行制表位", track, delegate(dynamic doc)
            {
                dynamic pf = _app.Selection.Paragraphs[1].Range.ParagraphFormat;
                pf.CharacterUnitLeftIndent = 0f;
                pf.CharacterUnitRightIndent = 0f;
                pf.CharacterUnitFirstLineIndent = 0f;
                pf.LeftIndent = (float)CmToPt(Math.Max(0.0, Math.Min(30.0, leftOffsetCm)));
                pf.RightIndent = 0f;
                pf.FirstLineIndent = 0f;
                pf.TabStops.ClearAll();
                for (int i = 0; i < segments.Count; i++)
                {
                    double cm = Math.Max(0.5, Math.Min(48.0, segments[i].EndCm));
                    pf.TabStops.Add((float)CmToPt(cm), WdTabAlignLeft, WdTabLeaderLines);
                }
            });
        }

        private static void AppendRunWithUnderline(dynamic sel, string text, bool underline)
        {
            sel.Font.Underline = underline ? 1 : 0;
            sel.TypeText(text);
        }

        public void InsertInlineUnderlineBlank(int charCount, string templatePreset, bool track)
        {
            ExecuteUndoable("插入行内下划线填空", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                sel.Collapse(WdCollapseEnd);
                if (templatePreset == "date")
                {
                    AppendRunWithUnderline(sel, "\u00A0\u00A0\u00A0\u00A0\u00A0\u00A0", true);
                    AppendRunWithUnderline(sel, "年", false);
                    AppendRunWithUnderline(sel, "\u00A0\u00A0\u00A0\u00A0", true);
                    AppendRunWithUnderline(sel, "月", false);
                    AppendRunWithUnderline(sel, "\u00A0\u00A0\u00A0\u00A0", true);
                    AppendRunWithUnderline(sel, "日", false);
                }
                else if (templatePreset == "name_id")
                {
                    AppendRunWithUnderline(sel, "姓名：", false);
                    AppendRunWithUnderline(sel, new string('\u00A0', 10), true);
                    AppendRunWithUnderline(sel, "  学号：", false);
                    AppendRunWithUnderline(sel, new string('\u00A0', 14), true);
                }
                else if (templatePreset == "sign")
                {
                    AppendRunWithUnderline(sel, "签字：", false);
                    AppendRunWithUnderline(sel, new string('\u00A0', 16), true);
                }
                else
                {
                    int n = Math.Max(2, Math.Min(60, charCount));
                    AppendRunWithUnderline(sel, new string('\u00A0', n * 2), true);
                }
                sel.Font.Underline = 0;
            });
        }

        private static int VisualCharWidth(string s)
        {
            int w = 0;
            if (string.IsNullOrEmpty(s)) return 0;
            for (int i = 0; i < s.Length; i++) w += s[i] > 127 ? 2 : 1;
            return w;
        }

        public void WrapSelectionWithUnderline(int minCharUnits, bool track)
        {
            ExecuteUndoable("文字加等宽下划线", track, delegate(dynamic doc)
            {
                dynamic sel = _app.Selection;
                int sStart = Convert.ToInt32(sel.Start);
                int sEnd = Convert.ToInt32(sel.End);
                if (sEnd <= sStart)
                {
                    throw new InvalidOperationException("请先在文档中选中要加下划线的文字。");
                }
                string raw = Convert.ToString(doc.Range(sStart, sEnd).Text) ?? "";
                if (raw.EndsWith("\r")) { sEnd--; raw = raw.Substring(0, raw.Length - 1); }
                string trimmed = raw.Trim();
                if (trimmed.Length == 0)
                {
                    throw new InvalidOperationException("请先选中非空文字。");
                }

                int targetUnits = Math.Max(2, Math.Min(60, minCharUnits)) * 2;
                int padTotal = Math.Max(2, targetUnits - VisualCharWidth(trimmed));
                int padLeft = padTotal / 2;
                int padRight = padTotal - padLeft;
                string padded = new string('\u00A0', padLeft) + trimmed + new string('\u00A0', padRight);

                dynamic target = doc.Range(sStart, sEnd);
                target.Text = padded;
                target = doc.Range(sStart, sStart + padded.Length);
                target.Font.Underline = 1;
                sel.SetRange(sStart + padded.Length, sStart + padded.Length);
                sel.Font.Underline = 0;
            });
        }

        private void AppendStoryText(dynamic storyObj, string text)
        {
            dynamic endR = storyObj.Range;
            endR.SetRange(Convert.ToInt32(endR.End) - 1, Convert.ToInt32(endR.End) - 1);
            endR.Text = text;
        }

        private void AppendStoryField(dynamic doc, dynamic storyObj, int fieldType)
        {
            dynamic endR = storyObj.Range;
            endR.SetRange(Convert.ToInt32(endR.End) - 1, Convert.ToInt32(endR.End) - 1);
            doc.Fields.Add(endR, fieldType, "", true);
        }

        private string PrepareHeaderLogoPng(string srcPath, double targetHeightCm)
        {
            double clampedCm = Math.Max(0.3, Math.Min(3.0, targetHeightCm <= 0 ? 1.0 : targetHeightCm));
            string outPath = Path.Combine(Path.GetTempPath(), "wc_hdr_logo_" + Guid.NewGuid().ToString("N") + ".png");
            using (System.Drawing.Image src = System.Drawing.Image.FromFile(srcPath))
            {
                using (System.Drawing.Bitmap bmp = new System.Drawing.Bitmap(src.Width, src.Height, System.Drawing.Imaging.PixelFormat.Format32bppArgb))
                {
                    using (System.Drawing.Graphics g = System.Drawing.Graphics.FromImage(bmp))
                    {
                        g.Clear(System.Drawing.Color.Transparent);
                        g.DrawImage(src, 0, 0, src.Width, src.Height);
                    }
                    float dpi = (float)(bmp.Height / (clampedCm / 2.54));
                    if (dpi < 10f) dpi = 10f;
                    bmp.SetResolution(dpi, dpi);
                    bmp.Save(outPath, System.Drawing.Imaging.ImageFormat.Png);
                }
            }
            return outPath;
        }

        private void AppendStoryNumPagesMinusOne(dynamic doc, dynamic storyObj, List<dynamic> innerFields, List<dynamic> outerFields)
        {
            dynamic endR = storyObj.Range;
            endR.SetRange(Convert.ToInt32(endR.End) - 1, Convert.ToInt32(endR.End) - 1);
            dynamic outerF = doc.Fields.Add(endR, WdFieldEmpty, "=  - 1", false);
            int insPos = Convert.ToInt32(outerF.Code.Start) + 2;
            dynamic innerR = storyObj.Range;
            innerR.SetRange(insPos, insPos);
            dynamic innerF = doc.Fields.Add(innerR, WdFieldNumPages, "", false);
            innerFields.Add(innerF);
            outerFields.Add(outerF);
        }

        private void ClearStoryHeaderFooterPair(dynamic sec, int hfIndex)
        {
            try
            {
                dynamic hr = sec.Headers[hfIndex].Range;
                hr.Text = "";
                hr.ParagraphFormat.Borders[WdBorderBottom].LineStyle = WdLineStyleNone;
            }
            catch { }
            try
            {
                sec.Footers[hfIndex].Range.Text = "";
            }
            catch { }
        }

        public void ApplyHeaderFooter(HeaderFooterSpec spec, bool track)
        {
            if (spec == null) return;
            ExecuteUndoable("设置页眉页脚", track, true, delegate(dynamic doc)
            {
                string tempLogoPng = null;
                List<dynamic> innerFields = new List<dynamic>();
                List<dynamic> outerFields = new List<dynamic>();
                List<dynamic> touchedFooters = new List<dynamic>();
                try
                {
                    if (!string.IsNullOrEmpty(spec.LogoFilePath) && File.Exists(spec.LogoFilePath))
                    {
                        tempLogoPng = PrepareHeaderLogoPng(spec.LogoFilePath, spec.LogoHeightCm);
                    }

                    int secCount = (int)doc.Sections.Count;
                    int startSec = 1;
                    int endSec = secCount;
                    bool multiSecExcludeCover = spec.ExcludeCoverPageNumber && spec.ApplyAllSections && secCount >= 2;
                    bool singleSecExcludeCover = spec.ExcludeCoverPageNumber && !multiSecExcludeCover;

                    if (multiSecExcludeCover)
                    {
                        dynamic covSec = doc.Sections[1];
                        ClearStoryHeaderFooterPair(covSec, WdHeaderFooterPrimary);
                        ClearStoryHeaderFooterPair(covSec, WdHeaderFooterFirstPage);
                        startSec = 2;
                        endSec = secCount;
                    }
                    else if (!spec.ApplyAllSections)
                    {
                        try
                        {
                            int curSecIdx = Convert.ToInt32(_app.Selection.Sections[1].Index);
                            startSec = curSecIdx;
                            endSec = curSecIdx;
                        }
                        catch { }
                    }

                    for (int si = startSec; si <= endSec; si++)
                    {
                        dynamic sec = doc.Sections[si];
                        if (multiSecExcludeCover)
                        {
                            sec.PageSetup.DifferentFirstPageHeaderFooter = 0;
                        }
                        else if (singleSecExcludeCover)
                        {
                            sec.PageSetup.DifferentFirstPageHeaderFooter = -1;
                            ClearStoryHeaderFooterPair(sec, WdHeaderFooterFirstPage);
                        }
                        else
                        {
                            sec.PageSetup.DifferentFirstPageHeaderFooter = spec.DifferentFirstPage ? -1 : 0;
                        }

                        // Header
                        dynamic hdr = sec.Headers[WdHeaderFooterPrimary];
                        try { hdr.LinkToPrevious = false; } catch { }
                        double printablePt = 415.0;
                        try
                        {
                            printablePt = Convert.ToDouble(sec.PageSetup.PageWidth)
                                - Convert.ToDouble(sec.PageSetup.LeftMargin)
                                - Convert.ToDouble(sec.PageSetup.RightMargin);
                            if (printablePt < 100.0) printablePt = 415.0;
                        }
                        catch { }

                        hdr.Range.Text = "";
                        try { hdr.Range.ParagraphFormat.TabStops.ClearAll(); } catch { }
                        string hText = spec.HeaderText ?? "";

                        if (tempLogoPng != null)
                        {
                            string pos = string.IsNullOrEmpty(spec.LogoPosition) ? "left" : spec.LogoPosition;
                            if (pos == "center")
                            {
                                dynamic imgR = hdr.Range;
                                imgR.Collapse(WdCollapseStart);
                                imgR.InlineShapes.AddPicture(tempLogoPng, false, true);
                                if (hText.Length > 0) AppendStoryText(hdr, "  " + hText);
                                hdr.Range.ParagraphFormat.Alignment = WdAlignCenter;
                            }
                            else if (pos == "right")
                            {
                                if (hText.Length > 0)
                                {
                                    dynamic pf = hdr.Range.ParagraphFormat;
                                    pf.TabStops.Add((float)printablePt, WdTabAlignRight, 0);
                                    if (spec.HeaderAlign == WdAlignCenter)
                                    {
                                        pf.TabStops.Add((float)(printablePt / 2.0), WdTabAlignCenter, 0);
                                        AppendStoryText(hdr, "\t" + hText + "\t");
                                    }
                                    else
                                    {
                                        AppendStoryText(hdr, hText + "\t");
                                    }
                                    dynamic endR = hdr.Range;
                                    endR.SetRange(Convert.ToInt32(endR.End) - 1, Convert.ToInt32(endR.End) - 1);
                                    endR.InlineShapes.AddPicture(tempLogoPng, false, true);
                                    hdr.Range.ParagraphFormat.Alignment = WdAlignLeft;
                                }
                                else
                                {
                                    dynamic imgR = hdr.Range;
                                    imgR.Collapse(WdCollapseStart);
                                    imgR.InlineShapes.AddPicture(tempLogoPng, false, true);
                                    hdr.Range.ParagraphFormat.Alignment = WdAlignRight;
                                }
                            }
                            else
                            {
                                dynamic imgR = hdr.Range;
                                imgR.Collapse(WdCollapseStart);
                                imgR.InlineShapes.AddPicture(tempLogoPng, false, true);
                                if (hText.Length > 0)
                                {
                                    dynamic pf = hdr.Range.ParagraphFormat;
                                    if (spec.HeaderAlign == WdAlignCenter)
                                    {
                                        pf.TabStops.Add((float)(printablePt / 2.0), WdTabAlignCenter, 0);
                                        AppendStoryText(hdr, "\t" + hText);
                                    }
                                    else if (spec.HeaderAlign == WdAlignRight)
                                    {
                                        pf.TabStops.Add((float)printablePt, WdTabAlignRight, 0);
                                        AppendStoryText(hdr, "\t" + hText);
                                    }
                                    else
                                    {
                                        AppendStoryText(hdr, "  " + hText);
                                    }
                                }
                                hdr.Range.ParagraphFormat.Alignment = WdAlignLeft;
                            }
                        }
                        else
                        {
                            hdr.Range.Text = hText;
                            hdr.Range.ParagraphFormat.Alignment = spec.HeaderAlign;
                        }

                        dynamic hr = hdr.Range;
                        hr.Font.NameFarEast = "宋体";
                        hr.Font.NameAscii = "Times New Roman";
                        hr.Font.NameOther = "Times New Roman";
                        hr.Font.Size = (float)Math.Max(7.0, spec.HeaderFontSizePt);
                        hr.ParagraphFormat.LeftIndent = 0f;
                        hr.ParagraphFormat.RightIndent = 0f;
                        hr.ParagraphFormat.FirstLineIndent = 0f;
                        hr.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;

                        dynamic hBot = hr.ParagraphFormat.Borders[WdBorderBottom];
                        if (spec.HeaderBorderStyle == "none")
                        {
                            hBot.LineStyle = WdLineStyleNone;
                        }
                        else if (spec.HeaderBorderStyle == "double")
                        {
                            hBot.LineStyle = WdLineStyleDouble;
                            hBot.LineWidth = WdLineWidth050pt;
                        }
                        else if (spec.HeaderBorderStyle == "thick_thin")
                        {
                            hBot.LineStyle = WdLineStyleThickThinSmallGap;
                            hBot.LineWidth = WdLineWidth150pt;
                        }
                        else
                        {
                            hBot.LineStyle = WdLineStyleSingle;
                            hBot.LineWidth = WdLineWidth075pt;
                        }

                        // Footer
                        dynamic ftr = sec.Footers[WdHeaderFooterPrimary];
                        try { ftr.LinkToPrevious = false; } catch { }
                        touchedFooters.Add(ftr);

                        if (multiSecExcludeCover && si == 2)
                        {
                            try
                            {
                                ftr.PageNumbers.RestartNumberingAtSection = true;
                                ftr.PageNumbers.StartingNumber = 1;
                            }
                            catch { }
                        }
                        else if (singleSecExcludeCover)
                        {
                            try
                            {
                                ftr.PageNumbers.RestartNumberingAtSection = true;
                                ftr.PageNumbers.StartingNumber = 0;
                            }
                            catch { }
                        }
                        else if (!spec.ExcludeCoverPageNumber)
                        {
                            try { ftr.PageNumbers.RestartNumberingAtSection = false; } catch { }
                        }

                        dynamic fr = ftr.Range;
                        fr.Text = "";
                        if (!string.IsNullOrEmpty(spec.FooterText))
                        {
                            AppendStoryText(ftr, spec.FooterText.Trim() + (spec.PageNumberStyle == "none" ? "" : "   "));
                        }

                        bool useNumPagesMinusOne = multiSecExcludeCover || singleSecExcludeCover;
                        string pns = spec.PageNumberStyle ?? "dash";
                        if (pns == "dash")
                        {
                            AppendStoryText(ftr, "- ");
                            AppendStoryField(doc, ftr, WdFieldPage);
                            AppendStoryText(ftr, " -");
                        }
                        else if (pns == "plain")
                        {
                            AppendStoryField(doc, ftr, WdFieldPage);
                        }
                        else if (pns == "cn")
                        {
                            AppendStoryText(ftr, "第 ");
                            AppendStoryField(doc, ftr, WdFieldPage);
                            AppendStoryText(ftr, " 页");
                        }
                        else if (pns == "cn_total")
                        {
                            AppendStoryText(ftr, "第 ");
                            AppendStoryField(doc, ftr, WdFieldPage);
                            AppendStoryText(ftr, " 页 / 共 ");
                            if (useNumPagesMinusOne) AppendStoryNumPagesMinusOne(doc, ftr, innerFields, outerFields);
                            else AppendStoryField(doc, ftr, WdFieldNumPages);
                            AppendStoryText(ftr, " 页");
                        }
                        else if (pns == "slash")
                        {
                            AppendStoryField(doc, ftr, WdFieldPage);
                            AppendStoryText(ftr, " / ");
                            if (useNumPagesMinusOne) AppendStoryNumPagesMinusOne(doc, ftr, innerFields, outerFields);
                            else AppendStoryField(doc, ftr, WdFieldNumPages);
                        }

                        dynamic frFinal = ftr.Range;
                        frFinal.Font.NameFarEast = "宋体";
                        frFinal.Font.NameAscii = "Times New Roman";
                        frFinal.Font.NameOther = "Times New Roman";
                        frFinal.Font.Size = 9f;
                        frFinal.ParagraphFormat.LeftIndent = 0f;
                        frFinal.ParagraphFormat.RightIndent = 0f;
                        frFinal.ParagraphFormat.FirstLineIndent = 0f;
                        frFinal.ParagraphFormat.CharacterUnitFirstLineIndent = 0f;
                        frFinal.ParagraphFormat.Alignment = spec.FooterAlign;
                        try { frFinal.Fields.Update(); } catch { }
                    }

                    if (innerFields.Count > 0)
                    {
                        try { doc.Repaginate(); } catch { }
                        for (int i = 0; i < innerFields.Count; i++)
                        {
                            try { innerFields[i].Update(); } catch { }
                        }
                        for (int i = 0; i < outerFields.Count; i++)
                        {
                            try { outerFields[i].Update(); } catch { }
                        }
                        for (int i = 0; i < touchedFooters.Count; i++)
                        {
                            try { touchedFooters[i].Range.Fields.Update(); } catch { }
                        }
                    }
                }
                finally
                {
                    if (tempLogoPng != null)
                    {
                        try { if (File.Exists(tempLogoPng)) File.Delete(tempLogoPng); } catch { }
                    }
                }
            });
        }

        public void ClearHeaderFooter(bool headerOnly, bool allSections, bool track)
        {
            ExecuteUndoable(headerOnly ? "清除页眉" : "清除页眉页脚", track, true, delegate(dynamic doc)
            {
                int startSec = 1;
                int endSec = (int)doc.Sections.Count;
                if (!allSections)
                {
                    try
                    {
                        int curSecIdx = Convert.ToInt32(_app.Selection.Sections[1].Index);
                        startSec = curSecIdx;
                        endSec = curSecIdx;
                    }
                    catch { }
                }
                for (int si = startSec; si <= endSec; si++)
                {
                    dynamic sec = doc.Sections[si];
                    dynamic hr = sec.Headers[WdHeaderFooterPrimary].Range;
                    hr.Text = "";
                    try { hr.ParagraphFormat.Borders[WdBorderBottom].LineStyle = WdLineStyleNone; } catch { }
                    if (!headerOnly)
                    {
                        sec.Footers[WdHeaderFooterPrimary].Range.Text = "";
                    }
                }
            });
        }

        public HeaderFooterSpec ReadCurrentHeaderFooter()
        {
            HeaderFooterSpec spec = new HeaderFooterSpec();
            if (!HasActiveDocument()) return spec;
            try
            {
                dynamic sec = _app.Selection.Sections[1];
                spec.DifferentFirstPage = Convert.ToInt32(sec.PageSetup.DifferentFirstPageHeaderFooter) != 0;
                dynamic hr = sec.Headers[WdHeaderFooterPrimary].Range;
                spec.HeaderText = (Convert.ToString(hr.Text) ?? "").Replace("\r", "").Trim();
                int ha = Convert.ToInt32(hr.ParagraphFormat.Alignment);
                spec.HeaderAlign = (ha >= 0 && ha <= 2) ? ha : 1;
            }
            catch { }
            return spec;
        }

        public string GetDocumentTitleText()
        {
            if (!HasActiveDocument()) return "";
            try
            {
                dynamic doc = _app.ActiveDocument;
                int maxP = Math.Min((int)doc.Paragraphs.Count, 15);
                for (int i = 1; i <= maxP; i++)
                {
                    string t = (Convert.ToString(doc.Paragraphs[i].Range.Text) ?? "").Replace("\r", "").Replace("\a", "").Trim();
                    if (t.Length > 0 && t.Length <= 80) return t;
                }
            }
            catch { }
            return "";
        }

        public string ExportSameDirPdf()
        {
            if (!HasActiveDocument()) throw new InvalidOperationException("当前没有打开的 Word 文档。");
            dynamic doc = _app.ActiveDocument;
            string fullName = Convert.ToString(doc.FullName) ?? "";
            if (!fullName.Contains("\\"))
            {
                string desktop = Environment.GetFolderPath(Environment.SpecialFolder.DesktopDirectory);
                string baseName = Path.GetFileNameWithoutExtension(Convert.ToString(doc.Name));
                if (string.IsNullOrEmpty(baseName)) baseName = "WordCraft_Export";
                fullName = Path.Combine(desktop, baseName + ".pdf");
            }
            else
            {
                fullName = Path.ChangeExtension(fullName, ".pdf");
            }
            doc.ExportAsFixedFormat(fullName, WdExportFormatPDF);
            return fullName;
        }

        public int AcceptAllRevisions()
        {
            if (!HasActiveDocument()) throw new InvalidOperationException("当前没有打开的 Word 文档。");
            dynamic doc = _app.ActiveDocument;
            int cnt = (int)doc.Revisions.Count;
            doc.AcceptAllRevisions();
            return cnt;
        }

        public int ClearAllComments()
        {
            if (!HasActiveDocument()) throw new InvalidOperationException("当前没有打开的 Word 文档。");
            dynamic doc = _app.ActiveDocument;
            int cnt = (int)doc.Comments.Count;
            doc.DeleteAllComments();
            return cnt;
        }
    }
}
