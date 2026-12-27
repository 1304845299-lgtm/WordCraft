using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Web.Script.Serialization;
using System.Xml.Linq;

namespace WordCraft
{
    public static class TemplateParser
    {
        private static readonly XNamespace W = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";

        private static string GetDataDir()
        {
            string dir = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordCraft");
            if (!Directory.Exists(dir)) Directory.CreateDirectory(dir);
            return dir;
        }

        public static List<DocumentTemplate> GetBuiltInTemplates()
        {
            List<DocumentTemplate> list = new List<DocumentTemplate>();

            DocumentTemplate paper = new DocumentTemplate();
            paper.Id = "builtin_academic_cn";
            paper.Name = "通用中文学术论文";
            paper.Source = "builtin";
            paper.Description = "标题黑体三号/四号/小四，正文宋体 + Times New Roman 小四，1.5倍行距，首行缩进2字符，三线表。";
            paper.TopMarginCm = 2.54;
            paper.BottomMarginCm = 2.54;
            paper.LeftMarginCm = 3.0;
            paper.RightMarginCm = 2.5;
            paper.Title = NewSpec("黑体", "Times New Roman", 18, true, 1, "multiple", 1.5, 12, 12, 0);
            paper.Heading1 = NewSpec("黑体", "Times New Roman", 16, true, 0, "multiple", 1.5, 12, 6, 0);
            paper.Heading2 = NewSpec("黑体", "Times New Roman", 14, true, 0, "multiple", 1.5, 8, 4, 0);
            paper.Heading3 = NewSpec("黑体", "Times New Roman", 12, true, 0, "multiple", 1.5, 6, 2, 0);
            paper.Body = NewSpec("宋体", "Times New Roman", 12, false, 3, "multiple", 1.5, 0, 0, 2);
            paper.ThreeLineTables = true;
            list.Add(paper);

            DocumentTemplate gov = new DocumentTemplate();
            gov.Id = "builtin_gov_gb9704";
            gov.Name = "党政机关公文 (GB/T 9704)";
            gov.Source = "builtin";
            gov.Description = "主标题方正小标宋二号居中固定32磅，正文仿宋_GB2312三号，固定值28磅行距，国标公文页边距。";
            gov.TopMarginCm = 3.7;
            gov.BottomMarginCm = 3.5;
            gov.LeftMarginCm = 2.8;
            gov.RightMarginCm = 2.6;
            gov.Title = NewSpec("方正小标宋简体", "Times New Roman", 22, false, 1, "exact", 32, 0, 12, 0);
            gov.Heading1 = NewSpec("黑体", "Times New Roman", 16, false, 3, "exact", 28, 0, 0, 2);
            gov.Heading2 = NewSpec("楷体_GB2312", "Times New Roman", 16, true, 3, "exact", 28, 0, 0, 2);
            gov.Heading3 = NewSpec("仿宋_GB2312", "Times New Roman", 16, true, 3, "exact", 28, 0, 0, 2);
            gov.Body = NewSpec("仿宋_GB2312", "Times New Roman", 16, false, 3, "exact", 28, 0, 0, 2);
            gov.ThreeLineTables = false;
            list.Add(gov);

            DocumentTemplate biz = new DocumentTemplate();
            biz.Id = "builtin_business";
            biz.Name = "现代商务报告";
            biz.Source = "builtin";
            biz.Description = "微软雅黑 + Segoe UI 现代无衬线风格，段后6磅，1.35倍行距，无首行缩进。";
            biz.TopMarginCm = 2.2;
            biz.BottomMarginCm = 2.2;
            biz.LeftMarginCm = 2.4;
            biz.RightMarginCm = 2.4;
            biz.Title = NewSpec("微软雅黑", "Segoe UI", 22, true, 0, "multiple", 1.25, 6, 12, 0);
            biz.Heading1 = NewSpec("微软雅黑", "Segoe UI", 15, true, 0, "multiple", 1.3, 14, 6, 0);
            biz.Heading2 = NewSpec("微软雅黑", "Segoe UI", 13, true, 0, "multiple", 1.3, 10, 4, 0);
            biz.Heading3 = NewSpec("微软雅黑", "Segoe UI", 12, true, 0, "multiple", 1.3, 8, 2, 0);
            biz.Body = NewSpec("微软雅黑", "Segoe UI", 10.5, false, 0, "multiple", 1.35, 0, 6, 0);
            biz.ThreeLineTables = true;
            list.Add(biz);

            return list;
        }

        private static StyleRuleSpec NewSpec(
            string ea, string ascii, double pt, bool bold, int align,
            string lineRule, double lineVal, double beforePt, double afterPt, double firstChars)
        {
            StyleRuleSpec s = new StyleRuleSpec();
            s.FontEastAsia = ea;
            s.FontAscii = ascii;
            s.FontSizePt = pt;
            s.Bold = bold;
            s.Alignment = align;
            s.LineSpacingRule = lineRule;
            s.LineSpacingValue = lineVal;
            s.SpaceBeforePt = beforePt;
            s.SpaceAfterPt = afterPt;
            s.FirstLineChars = firstChars;
            return s;
        }

        public static DocumentTemplate ParseDocxTemplate(string filePath)
        {
            if (string.IsNullOrEmpty(filePath) || !File.Exists(filePath))
            {
                throw new FileNotFoundException("未找到模板文件: " + filePath);
            }

            DocumentTemplate tpl = new DocumentTemplate();
            tpl.Name = Path.GetFileNameWithoutExtension(filePath);
            tpl.Source = "docx";
            tpl.Description = "从模板文件解析: " + Path.GetFileName(filePath);

            using (ZipArchive zip = ZipFile.OpenRead(filePath))
            {
                ZipArchiveEntry stylesEntry = zip.GetEntry("word/styles.xml");
                if (stylesEntry != null)
                {
                    using (Stream s = stylesEntry.Open())
                    {
                        XDocument xdoc = XDocument.Load(s);
                        StyleRuleSpec defaults = ExtractDocDefaults(xdoc);
                        tpl.Body = CloneSpec(defaults);
                        tpl.Title = CloneSpec(defaults);
                        tpl.Title.Bold = true;
                        tpl.Title.Alignment = 1;
                        tpl.Heading1 = CloneSpec(defaults);
                        tpl.Heading2 = CloneSpec(defaults);
                        tpl.Heading3 = CloneSpec(defaults);

                        ApplyStyleElement(xdoc, new string[] { "Normal", "a", "a0" }, tpl.Body, "正文");
                        ApplyStyleElement(xdoc, new string[] { "Title" }, tpl.Title, "标题");
                        ApplyStyleElement(xdoc, new string[] { "Heading1", "1" }, tpl.Heading1, "heading 1");
                        ApplyStyleElement(xdoc, new string[] { "Heading2", "2" }, tpl.Heading2, "heading 2");
                        ApplyStyleElement(xdoc, new string[] { "Heading3", "3" }, tpl.Heading3, "heading 3");
                    }
                }

                ZipArchiveEntry docEntry = zip.GetEntry("word/document.xml");
                if (docEntry != null)
                {
                    using (Stream s = docEntry.Open())
                    {
                        XDocument xdoc = XDocument.Load(s);
                        XElement pgMar = FirstDescendant(xdoc, W + "pgMar");
                        if (pgMar != null)
                        {
                            tpl.TopMarginCm = TwipsToCm(GetAttrDouble(pgMar, W + "top", 1440));
                            tpl.BottomMarginCm = TwipsToCm(GetAttrDouble(pgMar, W + "bottom", 1440));
                            tpl.LeftMarginCm = TwipsToCm(GetAttrDouble(pgMar, W + "left", 1800));
                            tpl.RightMarginCm = TwipsToCm(GetAttrDouble(pgMar, W + "right", 1800));
                            tpl.HeaderDistCm = TwipsToCm(GetAttrDouble(pgMar, W + "header", 851));
                            tpl.FooterDistCm = TwipsToCm(GetAttrDouble(pgMar, W + "footer", 992));
                        }
                    }
                }
            }

            return tpl;
        }

        private static StyleRuleSpec ExtractDocDefaults(XDocument stylesDoc)
        {
            StyleRuleSpec spec = new StyleRuleSpec();
            XElement docDefaults = FirstDescendant(stylesDoc, W + "docDefaults");
            if (docDefaults != null)
            {
                XElement rPr = FirstDescendant(docDefaults, W + "rPr");
                if (rPr != null) ParseRPr(rPr, spec);
                XElement pPr = FirstDescendant(docDefaults, W + "pPr");
                if (pPr != null) ParsePPr(pPr, spec);
            }
            return spec;
        }

        private static void ApplyStyleElement(XDocument stylesDoc, string[] styleIds, StyleRuleSpec target, string nameHint)
        {
            XElement matched = null;
            foreach (XElement st in stylesDoc.Descendants(W + "style"))
            {
                string type = GetAttrString(st, W + "type");
                if (type != "paragraph") continue;
                string id = GetAttrString(st, W + "styleId");
                XElement nameEl = st.Element(W + "name");
                string nameVal = nameEl != null ? GetAttrString(nameEl, W + "val").ToLowerInvariant() : "";

                for (int i = 0; i < styleIds.Length; i++)
                {
                    if (string.Equals(id, styleIds[i], StringComparison.OrdinalIgnoreCase))
                    {
                        matched = st;
                        break;
                    }
                }
                if (matched == null && !string.IsNullOrEmpty(nameHint) && nameVal == nameHint.ToLowerInvariant())
                {
                    matched = st;
                }
                if (matched != null) break;
            }

            if (matched == null) return;
            // Parse rPr BEFORE pPr so FontSizePt is known when converting w:beforeLines / w:afterLines!
            XElement rPr = matched.Element(W + "rPr");
            if (rPr != null) ParseRPr(rPr, target);
            XElement pPr = matched.Element(W + "pPr");
            if (pPr != null) ParsePPr(pPr, target);
        }

        private static void ParseRPr(XElement rPr, StyleRuleSpec target)
        {
            XElement rFonts = rPr.Element(W + "rFonts");
            if (rFonts != null)
            {
                string ea = GetAttrString(rFonts, W + "eastAsia");
                string ascii = GetAttrString(rFonts, W + "ascii");
                if (ea.Length > 0) target.FontEastAsia = ea;
                if (ascii.Length > 0) target.FontAscii = ascii;
            }
            XElement sz = rPr.Element(W + "sz");
            if (sz != null)
            {
                double halfPts = GetAttrDouble(sz, W + "val", 0);
                if (halfPts > 0) target.FontSizePt = halfPts / 2.0;
            }
            XElement b = rPr.Element(W + "b");
            if (b != null)
            {
                string bVal = GetAttrString(b, W + "val");
                target.Bold = bVal != "0" && !string.Equals(bVal, "false", StringComparison.OrdinalIgnoreCase);
            }
            XElement it = rPr.Element(W + "i");
            if (it != null)
            {
                string iVal = GetAttrString(it, W + "val");
                target.Italic = iVal != "0" && !string.Equals(iVal, "false", StringComparison.OrdinalIgnoreCase);
            }
        }

        private static void ParsePPr(XElement pPr, StyleRuleSpec target)
        {
            XElement jc = pPr.Element(W + "jc");
            if (jc != null)
            {
                string val = GetAttrString(jc, W + "val").ToLowerInvariant();
                if (val == "center") target.Alignment = 1;
                else if (val == "right") target.Alignment = 2;
                else if (val == "both" || val == "distribute") target.Alignment = 3;
                else target.Alignment = 0;
            }

            XElement spacing = pPr.Element(W + "spacing");
            if (spacing != null)
            {
                double lineRefPt = Math.Max(10.5, target.FontSizePt);
                string beforeStr = GetAttrString(spacing, W + "before");
                string beforeLinesStr = GetAttrString(spacing, W + "beforeLines");
                if (beforeStr.Length > 0) target.SpaceBeforePt = Math.Round(ParseDouble(beforeStr, 0) / 20.0, 1);
                else if (beforeLinesStr.Length > 0) target.SpaceBeforePt = Math.Round((ParseDouble(beforeLinesStr, 0) / 100.0) * lineRefPt, 1);

                string afterStr = GetAttrString(spacing, W + "after");
                string afterLinesStr = GetAttrString(spacing, W + "afterLines");
                if (afterStr.Length > 0) target.SpaceAfterPt = Math.Round(ParseDouble(afterStr, 0) / 20.0, 1);
                else if (afterLinesStr.Length > 0) target.SpaceAfterPt = Math.Round((ParseDouble(afterLinesStr, 0) / 100.0) * lineRefPt, 1);

                string lineStr = GetAttrString(spacing, W + "line");
                string lineRule = GetAttrString(spacing, W + "lineRule").ToLowerInvariant();
                if (lineStr.Length > 0)
                {
                    double rawLine = ParseDouble(lineStr, 240);
                    if (lineRule == "exact" || lineRule == "atleast")
                    {
                        target.LineSpacingRule = "exact";
                        target.LineSpacingValue = rawLine / 20.0;
                    }
                    else
                    {
                        target.LineSpacingRule = "multiple";
                        target.LineSpacingValue = Math.Round(rawLine / 240.0, 2);
                    }
                }
            }

            XElement ind = pPr.Element(W + "ind");
            if (ind != null)
            {
                string flChars = GetAttrString(ind, W + "firstLineChars");
                string flTwips = GetAttrString(ind, W + "firstLine");
                string hChars = GetAttrString(ind, W + "hangingChars");
                string hTwips = GetAttrString(ind, W + "hanging");

                if (flChars.Length > 0)
                {
                    target.FirstLineChars = Math.Round(ParseDouble(flChars, 0) / 100.0, 2);
                }
                else if (flTwips.Length > 0 && target.FontSizePt > 0)
                {
                    target.FirstLineChars = Math.Round((ParseDouble(flTwips, 0) / 20.0) / target.FontSizePt, 1);
                }

                if (hChars.Length > 0)
                {
                    target.HangingChars = Math.Round(ParseDouble(hChars, 0) / 100.0, 2);
                }
                else if (hTwips.Length > 0 && target.FontSizePt > 0)
                {
                    target.HangingChars = Math.Round((ParseDouble(hTwips, 0) / 20.0) / target.FontSizePt, 1);
                }
            }
        }

        private static StyleRuleSpec CloneSpec(StyleRuleSpec src)
        {
            StyleRuleSpec c = new StyleRuleSpec();
            c.FontEastAsia = src.FontEastAsia;
            c.FontAscii = src.FontAscii;
            c.FontSizePt = src.FontSizePt;
            c.Bold = src.Bold;
            c.Italic = src.Italic;
            c.Alignment = src.Alignment;
            c.LineSpacingRule = src.LineSpacingRule;
            c.LineSpacingValue = src.LineSpacingValue;
            c.SpaceBeforePt = src.SpaceBeforePt;
            c.SpaceAfterPt = src.SpaceAfterPt;
            c.FirstLineChars = src.FirstLineChars;
            c.HangingChars = src.HangingChars;
            return c;
        }

        private static XElement FirstDescendant(XContainer container, XName name)
        {
            foreach (XElement el in container.Descendants(name)) return el;
            return null;
        }

        private static string GetAttrString(XElement el, XName name)
        {
            XAttribute a = el.Attribute(name);
            return a != null && a.Value != null ? a.Value : "";
        }

        private static double GetAttrDouble(XElement el, XName name, double fallback)
        {
            return ParseDouble(GetAttrString(el, name), fallback);
        }

        private static double ParseDouble(string s, double fallback)
        {
            double v;
            return double.TryParse(s, out v) ? v : fallback;
        }

        private static double TwipsToCm(double twips)
        {
            return Math.Round((twips / 20.0) / 28.3464567, 2);
        }

        public static List<DocumentTemplate> LoadCustomTemplates()
        {
            string file = Path.Combine(GetDataDir(), "templates.json");
            if (!File.Exists(file)) return new List<DocumentTemplate>();
            try
            {
                string json = File.ReadAllText(file);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                List<DocumentTemplate> res = ser.Deserialize<List<DocumentTemplate>>(json);
                return res ?? new List<DocumentTemplate>();
            }
            catch
            {
                return new List<DocumentTemplate>();
            }
        }

        public static void SaveCustomTemplates(List<DocumentTemplate> customTemplates)
        {
            string file = Path.Combine(GetDataDir(), "templates.json");
            JavaScriptSerializer ser = new JavaScriptSerializer();
            File.WriteAllText(file, ser.Serialize(customTemplates));
        }

        public static List<CustomQuickStyle> LoadCustomStyles()
        {
            string file = Path.Combine(GetDataDir(), "quick_styles.json");
            if (!File.Exists(file)) return new List<CustomQuickStyle>();
            try
            {
                string json = File.ReadAllText(file);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                List<CustomQuickStyle> res = ser.Deserialize<List<CustomQuickStyle>>(json);
                return res ?? new List<CustomQuickStyle>();
            }
            catch
            {
                return new List<CustomQuickStyle>();
            }
        }

        public static void SaveCustomStyles(List<CustomQuickStyle> styles)
        {
            string file = Path.Combine(GetDataDir(), "quick_styles.json");
            JavaScriptSerializer ser = new JavaScriptSerializer();
            File.WriteAllText(file, ser.Serialize(styles));
        }

        public static List<ReferenceItem> LoadReferences()
        {
            string file = Path.Combine(GetDataDir(), "references.json");
            if (!File.Exists(file)) return new List<ReferenceItem>();
            try
            {
                string json = File.ReadAllText(file, System.Text.Encoding.UTF8);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                List<ReferenceItem> res = ser.Deserialize<List<ReferenceItem>>(json);
                if (res == null) return new List<ReferenceItem>();
                for (int i = 0; i < res.Count; i++)
                {
                    if (res[i] != null && string.IsNullOrEmpty(res[i].Id))
                    {
                        res[i].Id = Guid.NewGuid().ToString("N");
                    }
                }
                return res;
            }
            catch
            {
                return new List<ReferenceItem>();
            }
        }

        public static void SaveReferences(List<ReferenceItem> items)
        {
            string file = Path.Combine(GetDataDir(), "references.json");
            JavaScriptSerializer ser = new JavaScriptSerializer();
            File.WriteAllText(file, ser.Serialize(items ?? new List<ReferenceItem>()), System.Text.Encoding.UTF8);
        }

        public static bool IsPersistableDocumentKey(string docKey)
        {
            if (string.IsNullOrEmpty(docKey)) return false;
            string trimmed = docKey.Trim();
            if (trimmed.Length == 0) return false;
            return trimmed.IndexOf('\\') >= 0 || trimmed.IndexOf('/') >= 0;
        }

        private static string ComputeDocKeyHash(string docKey)
        {
            string norm = docKey.Trim().ToLowerInvariant();
            byte[] bytes = System.Text.Encoding.UTF8.GetBytes(norm);
            byte[] hash;
            using (System.Security.Cryptography.SHA256 sha = System.Security.Cryptography.SHA256.Create())
            {
                hash = sha.ComputeHash(bytes);
            }
            System.Text.StringBuilder sb = new System.Text.StringBuilder(16);
            for (int i = 0; i < 8; i++)
            {
                sb.Append(hash[i].ToString("x2"));
            }
            return sb.ToString();
        }

        public static string GetDocumentRefFilePath(string docKey)
        {
            if (!IsPersistableDocumentKey(docKey)) return "";
            return Path.Combine(GetDataDir(), "refs_" + ComputeDocKeyHash(docKey) + ".json");
        }

        public static string GetDocumentAssetFilePath(string docKey)
        {
            if (!IsPersistableDocumentKey(docKey)) return "";
            return Path.Combine(GetDataDir(), "assets_" + ComputeDocKeyHash(docKey) + ".json");
        }

        public static DocumentAssetDrafts LoadAssetDraftsForDocument(string docKey)
        {
            DocumentAssetDrafts empty = new DocumentAssetDrafts();
            string file = GetDocumentAssetFilePath(docKey);
            if (string.IsNullOrEmpty(file)) return empty;

            if (File.Exists(file))
            {
                try
                {
                    string json = File.ReadAllText(file, System.Text.Encoding.UTF8);
                    JavaScriptSerializer ser = new JavaScriptSerializer();
                    DocumentAssetDrafts loaded = ser.Deserialize<DocumentAssetDrafts>(json);
                    if (loaded == null) return empty;
                    if (loaded.ReferenceDrafts == null) loaded.ReferenceDrafts = new List<ReferenceItem>();
                    if (loaded.Images == null) loaded.Images = new List<ImageAssetItem>();
                    if (loaded.Tables == null) loaded.Tables = new List<TableAssetItem>();
                    for (int i = 0; i < loaded.ReferenceDrafts.Count; i++)
                    {
                        ReferenceItem r = loaded.ReferenceDrafts[i];
                        if (r == null) continue;
                        if (string.IsNullOrEmpty(r.Id)) r.Id = Guid.NewGuid().ToString("N");
                        r.IsUserAdded = true;
                    }
                    for (int i = 0; i < loaded.Images.Count; i++)
                    {
                        if (loaded.Images[i] != null && string.IsNullOrEmpty(loaded.Images[i].Id))
                            loaded.Images[i].Id = Guid.NewGuid().ToString("N");
                    }
                    for (int i = 0; i < loaded.Tables.Count; i++)
                    {
                        if (loaded.Tables[i] != null && string.IsNullOrEmpty(loaded.Tables[i].Id))
                            loaded.Tables[i].Id = Guid.NewGuid().ToString("N");
                        if (loaded.Tables[i] != null && loaded.Tables[i].Headers == null)
                            loaded.Tables[i].Headers = new string[0];
                        if (loaded.Tables[i] != null && loaded.Tables[i].Rows == null)
                            loaded.Tables[i].Rows = new List<string[]>();
                    }
                    return loaded;
                }
                catch
                {
                    return empty;
                }
            }

            // Fallback migration from legacy per-document refs_<hash>.json
            List<ReferenceItem> legacyRefs = LoadReferencesForDocument(docKey);
            if (legacyRefs.Count > 0)
            {
                for (int i = 0; i < legacyRefs.Count; i++) legacyRefs[i].IsUserAdded = true;
                empty.ReferenceDrafts = legacyRefs;
            }
            return empty;
        }

        public static void SaveAssetDraftsForDocument(string docKey, DocumentAssetDrafts drafts)
        {
            string file = GetDocumentAssetFilePath(docKey);
            if (string.IsNullOrEmpty(file)) return;
            string legacyFile = GetDocumentRefFilePath(docKey);

            int refCount = (drafts != null && drafts.ReferenceDrafts != null) ? drafts.ReferenceDrafts.Count : 0;
            int imgCount = (drafts != null && drafts.Images != null) ? drafts.Images.Count : 0;
            int tblCount = (drafts != null && drafts.Tables != null) ? drafts.Tables.Count : 0;

            if (refCount == 0 && imgCount == 0 && tblCount == 0)
            {
                try { if (File.Exists(file)) File.Delete(file); } catch { }
                try { if (!string.IsNullOrEmpty(legacyFile) && File.Exists(legacyFile)) File.Delete(legacyFile); } catch { }
                return;
            }

            JavaScriptSerializer ser = new JavaScriptSerializer();
            File.WriteAllText(file, ser.Serialize(drafts), System.Text.Encoding.UTF8);
            try { if (!string.IsNullOrEmpty(legacyFile) && File.Exists(legacyFile)) File.Delete(legacyFile); } catch { }
        }

        public static UserSettings LoadUserSettings()
        {
            string file = Path.Combine(GetDataDir(), "settings.json");
            if (!File.Exists(file)) return new UserSettings();
            try
            {
                string json = File.ReadAllText(file, System.Text.Encoding.UTF8);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                UserSettings res = ser.Deserialize<UserSettings>(json);
                return res ?? new UserSettings();
            }
            catch
            {
                return new UserSettings();
            }
        }

        public static void SaveUserSettings(UserSettings settings)
        {
            try
            {
                string file = Path.Combine(GetDataDir(), "settings.json");
                JavaScriptSerializer ser = new JavaScriptSerializer();
                File.WriteAllText(file, ser.Serialize(settings ?? new UserSettings()), System.Text.Encoding.UTF8);
            }
            catch { }
        }

        public static List<ReferenceItem> LoadReferencesForDocument(string docKey)
        {
            string file = GetDocumentRefFilePath(docKey);
            if (string.IsNullOrEmpty(file) || !File.Exists(file)) return new List<ReferenceItem>();
            try
            {
                string json = File.ReadAllText(file, System.Text.Encoding.UTF8);
                JavaScriptSerializer ser = new JavaScriptSerializer();
                List<ReferenceItem> res = ser.Deserialize<List<ReferenceItem>>(json);
                if (res == null) return new List<ReferenceItem>();
                for (int i = 0; i < res.Count; i++)
                {
                    if (res[i] != null && string.IsNullOrEmpty(res[i].Id))
                    {
                        res[i].Id = Guid.NewGuid().ToString("N");
                    }
                }
                return res;
            }
            catch
            {
                return new List<ReferenceItem>();
            }
        }

        public static void SaveReferencesForDocument(string docKey, List<ReferenceItem> items)
        {
            string file = GetDocumentRefFilePath(docKey);
            if (string.IsNullOrEmpty(file)) return;
            if (items == null || items.Count == 0)
            {
                try { if (File.Exists(file)) File.Delete(file); } catch { }
                return;
            }
            JavaScriptSerializer ser = new JavaScriptSerializer();
            File.WriteAllText(file, ser.Serialize(items), System.Text.Encoding.UTF8);
        }

        public static List<TocTemplateSpec> GetBuiltInTocTemplates()
        {
            List<TocTemplateSpec> list = new List<TocTemplateSpec>();

            TocTemplateSpec t1 = new TocTemplateSpec();
            t1.Name = "中文学术论文标准目录";
            t1.TitleText = "目  录";
            t1.TitleFontEa = "黑体";
            t1.TitleFontAscii = "Times New Roman";
            t1.TitleSizePt = 16.0;
            t1.TitleBold = true;
            t1.TitleAlign = 1;
            t1.MaxLevel = 3;
            t1.LeaderStyle = 1;
            t1.RightAlignPageNumbers = true;
            t1.Level1FontEa = "黑体";
            t1.Level1SizePt = 12.0;
            t1.Level1Bold = true;
            t1.Level2FontEa = "宋体";
            t1.Level2SizePt = 12.0;
            t1.Level3FontEa = "宋体";
            t1.Level3SizePt = 12.0;
            t1.LineSpacingMultiple = 1.5;
            t1.InsertPageBreakAfter = true;
            list.Add(t1);

            TocTemplateSpec t2 = new TocTemplateSpec();
            t2.Name = "简洁现代商务目录";
            t2.TitleText = "目 录";
            t2.TitleFontEa = "微软雅黑";
            t2.TitleFontAscii = "Segoe UI";
            t2.TitleSizePt = 16.0;
            t2.TitleBold = true;
            t2.TitleAlign = 0;
            t2.MaxLevel = 2;
            t2.LeaderStyle = 2;
            t2.RightAlignPageNumbers = true;
            t2.Level1FontEa = "微软雅黑";
            t2.Level1SizePt = 12.0;
            t2.Level1Bold = true;
            t2.Level2FontEa = "微软雅黑";
            t2.Level2SizePt = 10.5;
            t2.Level3FontEa = "微软雅黑";
            t2.Level3SizePt = 10.5;
            t2.LineSpacingMultiple = 1.25;
            t2.InsertPageBreakAfter = true;
            list.Add(t2);

            TocTemplateSpec t3 = new TocTemplateSpec();
            t3.Name = "英文 / SCI 目录 (Contents)";
            t3.TitleText = "Contents";
            t3.TitleFontEa = "Times New Roman";
            t3.TitleFontAscii = "Times New Roman";
            t3.TitleSizePt = 16.0;
            t3.TitleBold = true;
            t3.TitleAlign = 1;
            t3.MaxLevel = 3;
            t3.LeaderStyle = 1;
            t3.RightAlignPageNumbers = true;
            t3.Level1FontEa = "Times New Roman";
            t3.Level1SizePt = 12.0;
            t3.Level1Bold = true;
            t3.Level2FontEa = "Times New Roman";
            t3.Level2SizePt = 12.0;
            t3.Level3FontEa = "Times New Roman";
            t3.Level3SizePt = 12.0;
            t3.LineSpacingMultiple = 1.25;
            t3.InsertPageBreakAfter = true;
            list.Add(t3);

            return list;
        }
    }
}
