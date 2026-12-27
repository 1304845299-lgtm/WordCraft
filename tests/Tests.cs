using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using WordCraft;

class Program
{
    private static void AssertEqual(string label, string expected, string actual)
    {
        if (expected != actual)
        {
            throw new Exception("FAIL [" + label + "]\nExpected: " + expected + "\nActual:   " + actual);
        }
        Console.WriteLine("PASS: " + label);
    }

    private static void AssertTrue(string label, bool cond)
    {
        if (!cond)
        {
            throw new Exception("FAIL [" + label + "]");
        }
        Console.WriteLine("PASS: " + label);
    }

    static int Main()
    {
        try
        {
            // 1. Chinese font sizes
            AssertEqual("PtToChineseLabel 12 -> 小四", "小四", ChineseTypography.PtToChineseLabel(12.0));
            AssertEqual("PtToChineseLabel 16 -> 三号", "三号", ChineseTypography.PtToChineseLabel(16.0));
            AssertEqual("PtToChineseLabel 10.5 -> 五号", "五号", ChineseTypography.PtToChineseLabel(10.5));

            // 2. Merge PDF broken lines
            string pdf = "这是一段被PDF\n强行切断的句子，\n需要合并。\n\n1 引言\n这是第二段。";
            string merged = ChineseTypography.MergePdfLineBreaks(pdf);
            AssertTrue("MergePdfLineBreaks joins broken sentence", merged.Contains("这是一段被PDF强行切断的句子，需要合并。"));
            AssertTrue("MergePdfLineBreaks preserves heading", merged.Contains("\r1 引言\r这是第二段。"));

            // 3. Clean spaces & blank lines
            string dirty = "    开头有空格  中间   多个\r\n\r\n\t第二行   ";
            AssertEqual("CleanSpacesAndBlankLines", "开头有空格 中间 多个\r第二行", ChineseTypography.CleanSpacesAndBlankLines(dirty));

            // 4. Smart Chinese punctuation (protect decimal 3.14 & URL)
            string punctIn = "测试一下,价格是3.14元,网址是https://example.com/a,b(参考)你好\"世界\"!";
            string punctOut = ChineseTypography.NormalizeChinesePunctuation(punctIn);
            AssertTrue("NormalizeChinesePunctuation protects 3.14", punctOut.Contains("3.14"));
            AssertTrue("NormalizeChinesePunctuation protects URL", punctOut.Contains("https://example.com/a,b"));
            AssertTrue("NormalizeChinesePunctuation converts commas", punctOut.Contains("测试一下，价格是"));
            AssertTrue("NormalizeChinesePunctuation converts parens", punctOut.Contains("（参考）"));
            AssertTrue("NormalizeChinesePunctuation converts quotes", punctOut.Contains("“世界”"));

            // 5. Pangu spacing & FullWidth -> HalfWidth
            AssertEqual("AddPanguSpacing", "使用 Word 插件提升 2026 年效率", ChineseTypography.AddPanguSpacing("使用Word插件提升2026年效率"));
            AssertEqual("FullWidthToHalfWidth", "2026年ABC测试，你好", ChineseTypography.FullWidthToHalfWidth("２０２６年ＡＢＣ测试，你好"));

            // 6. BibTeX parsing & Reference formatting
            string bib = "@article{vaswani2017,\n  author={Vaswani, Ashish and Shazeer, Noam},\n  title={Attention Is All You Need},\n  journal={NeurIPS},\n  year={2017},\n  pages={5998--6008}\n}";
            List<ReferenceItem> refs = ChineseTypography.ParseBibTeX(bib);
            AssertTrue("ParseBibTeX count == 1", refs.Count == 1);
            string gbt = ChineseTypography.FormatReference(refs[0], "GBT7714");
            string apa = ChineseTypography.FormatReference(refs[0], "APA");
            string ieee = ChineseTypography.FormatReference(refs[0], "IEEE");
            AssertTrue("FormatReference GBT7714", gbt.Contains("[J]") && gbt.Contains("5998-6008"));
            AssertTrue("FormatReference APA", apa.Contains("(2017)."));
            AssertTrue("FormatReference IEEE", ieee.Contains("pp. 5998-6008"));

            // 7. DOCX Template parser
            string tempDocx = Path.Combine(Path.GetTempPath(), "wc_test_" + Guid.NewGuid().ToString("N") + ".docx");
            try
            {
                using (ZipArchive zip = ZipFile.Open(tempDocx, ZipArchiveMode.Create))
                {
                    ZipArchiveEntry st = zip.CreateEntry("word/styles.xml");
                    using (StreamWriter sw = new StreamWriter(st.Open()))
                    {
                        sw.Write(
                            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                            "<w:styles xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                            "  <w:style w:type=\"paragraph\" w:styleId=\"Normal\">" +
                            "    <w:name w:val=\"Normal\"/>" +
                            "    <w:pPr><w:spacing w:line=\"560\" w:lineRule=\"exact\"/><w:ind w:firstLineChars=\"200\"/><w:jc w:val=\"both\"/></w:pPr>" +
                            "    <w:rPr><w:rFonts w:ascii=\"Times New Roman\" w:eastAsia=\"仿宋_GB2312\"/><w:sz w:val=\"32\"/></w:rPr>" +
                            "  </w:style>" +
                            "</w:styles>");
                    }
                    ZipArchiveEntry doc = zip.CreateEntry("word/document.xml");
                    using (StreamWriter sw = new StreamWriter(doc.Open()))
                    {
                        sw.Write(
                            "<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
                            "<w:document xmlns:w=\"http://schemas.openxmlformats.org/wordprocessingml/2006/main\">" +
                            "  <w:body><w:sectPr><w:pgMar w:top=\"2098\" w:right=\"1474\" w:bottom=\"1984\" w:left=\"1587\" w:header=\"851\" w:footer=\"992\"/></w:sectPr></w:body>" +
                            "</w:document>");
                    }
                }

                DocumentTemplate parsed = TemplateParser.ParseDocxTemplate(tempDocx);
                AssertEqual("TemplateParser EastAsia font", "仿宋_GB2312", parsed.Body.FontEastAsia);
                AssertEqual("TemplateParser Ascii font", "Times New Roman", parsed.Body.FontAscii);
                AssertTrue("TemplateParser fontSize 16pt", Math.Abs(parsed.Body.FontSizePt - 16.0) < 0.01);
                AssertTrue("TemplateParser firstLineChars 2.0", Math.Abs(parsed.Body.FirstLineChars - 2.0) < 0.01);
                AssertEqual("TemplateParser lineRule exact", "exact", parsed.Body.LineSpacingRule);
                AssertTrue("TemplateParser exact line 28pt", Math.Abs(parsed.Body.LineSpacingValue - 28.0) < 0.1);
                AssertTrue("TemplateParser TopMargin ~3.7cm", Math.Abs(parsed.TopMarginCm - 3.7) < 0.08);
            }
            finally
            {
                if (File.Exists(tempDocx)) File.Delete(tempDocx);
            }

            // 8. Heading prefix stripping & hierarchical renumbering
            AssertEqual("StripHeadingPrefix 1.1", "实验背景", ChineseTypography.StripHeadingPrefix("1.1 实验背景"));
            AssertEqual("StripHeadingPrefix 第一章", "引言", ChineseTypography.StripHeadingPrefix("第一章 引言"));
            AssertEqual("StripHeadingPrefix 一、", "研究目标", ChineseTypography.StripHeadingPrefix("一、研究目标"));

            List<KeyValuePair<int, string>> headings = new List<KeyValuePair<int, string>>();
            headings.Add(new KeyValuePair<int, string>(1, "1 引言"));
            headings.Add(new KeyValuePair<int, string>(1, "1.1 实验背景与数据")); // promoted to H1 -> becomes "2 ..."
            headings.Add(new KeyValuePair<int, string>(2, "实验细节"));          // -> "2.1 实验细节"
            headings.Add(new KeyValuePair<int, string>(3, "数据集"));            // -> "2.1.1 数据集"
            headings.Add(new KeyValuePair<int, string>(1, "2 总结与展望"));      // -> "3 总结与展望"
            List<string> renum = ChineseTypography.ComputeRenumberedHeadings(headings);
            AssertEqual("Renumber H1[0]", "1 引言", renum[0]);
            AssertEqual("Renumber promoted H1[1]", "2 实验背景与数据", renum[1]);
            AssertEqual("Renumber H2", "2.1 实验细节", renum[2]);
            AssertEqual("Renumber H3", "2.1.1 数据集", renum[3]);
            AssertEqual("Renumber shifted H1[2]", "3 总结与展望", renum[4]);

            // 9. Thousands-separator protection in NormalizeChinesePunctuation
            string thouOut = ChineseTypography.NormalizeChinesePunctuation("超过 4,000 字,效率提升3.14倍!");
            AssertTrue("NormalizeChinesePunctuation preserves 4,000", thouOut.Contains("4,000") && !thouOut.Contains("4，000"));
            AssertTrue("NormalizeChinesePunctuation fixes comma after 4,000", thouOut.Contains("4,000 字，效率提升3.14倍！"));

            // 10. Expanded heading recognition (and rejecting body/decimal lines)
            AssertTrue("DetectHeadingLevel 第一节 -> 2", ChineseTypography.DetectHeadingLevel("第一节 背景介绍") == 2);
            AssertTrue("DetectHeadingLevel 第 1.1 节 -> 2", ChineseTypography.DetectHeadingLevel("第 1.1 节 研究背景") == 2);
            AssertTrue("DetectHeadingLevel 第 1.1.1 节 -> 3", ChineseTypography.DetectHeadingLevel("第 1.1.1 节 细节分析") == 3);
            AssertTrue("DetectHeadingLevel （第 1.1.1 节） -> 3", ChineseTypography.DetectHeadingLevel("（第 1.1.1 节）细节分析") == 3);
            AssertTrue("DetectHeadingLevel 1. 引言 -> 1", ChineseTypography.DetectHeadingLevel("1. 引言") == 1);
            AssertTrue("DetectHeadingLevel 1、引言 -> 1", ChineseTypography.DetectHeadingLevel("1、引言") == 1);
            AssertTrue("DetectHeadingLevel (一) 总体设计 -> 2", ChineseTypography.DetectHeadingLevel("(一) 总体设计") == 2);
            AssertTrue("DetectHeadingLevel long body rejected", ChineseTypography.DetectHeadingLevel("（第 1.1.1 节）实验表明，当用户按下 Ctrl+A 选中超过 4,000 字的大选区时，极易导致消息队列堆积。") == 0);
            AssertTrue("DetectHeadingLevel decimal rejected", ChineseTypography.DetectHeadingLevel("3.14 倍效率提升") == 0);

            // 11. Reference library persistence round-trip (backup & restore existing file)
            string refFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordCraft", "references.json");
            bool hadRefFile = File.Exists(refFile);
            byte[] refBackup = hadRefFile ? File.ReadAllBytes(refFile) : null;
            try
            {
                List<ReferenceItem> testRefs = new List<ReferenceItem>();
                ReferenceItem r1 = new ReferenceItem();
                r1.Id = "persist_id_01";
                r1.Authors = "张明远";
                r1.Title = "本地文献库持久化测试";
                r1.Journal = "计算机学报";
                r1.Year = "2026";
                r1.Doi = "10.12345/wordcraft.2026.001";
                testRefs.Add(r1);
                TemplateParser.SaveReferences(testRefs);

                List<ReferenceItem> loaded = TemplateParser.LoadReferences();
                AssertTrue("LoadReferences count == 1", loaded.Count == 1);
                AssertEqual("LoadReferences preserves Id", "persist_id_01", loaded[0].Id);
                AssertEqual("LoadReferences preserves Chinese title", "本地文献库持久化测试", loaded[0].Title);
                AssertEqual("LoadReferences preserves DOI", "10.12345/wordcraft.2026.001", loaded[0].Doi);
            }
            finally
            {
                if (hadRefFile) File.WriteAllBytes(refFile, refBackup);
                else if (File.Exists(refFile)) File.Delete(refFile);
            }

            // 12. ThemeResources XAML parse (including unified ComboBox & ComboBoxItem styles) + system font enumeration
            Exception uiTestErr = null;
            int sysFontCount = 0;
            bool hasCommonFont = false;
            bool hasComboStyle = false;
            bool hasComboItemStyle = false;
            System.Threading.Thread sta = new System.Threading.Thread(delegate()
            {
                try
                {
                    System.Windows.ResourceDictionary rd = ThemeResources.GetThemeDictionary();
                    hasComboStyle = rd.Contains(typeof(System.Windows.Controls.ComboBox));
                    hasComboItemStyle = rd.Contains(typeof(System.Windows.Controls.ComboBoxItem));
                    List<string> fonts = MainPanel.GetInstalledSystemFonts();
                    sysFontCount = fonts.Count;
                    for (int i = 0; i < fonts.Count; i++)
                    {
                        if (string.Equals(fonts[i], "Arial", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(fonts[i], "Times New Roman", StringComparison.OrdinalIgnoreCase) ||
                            string.Equals(fonts[i], "Segoe UI", StringComparison.OrdinalIgnoreCase))
                        {
                            hasCommonFont = true;
                            break;
                        }
                    }
                }
                catch (Exception ex)
                {
                    uiTestErr = ex;
                }
            });
            sta.SetApartmentState(System.Threading.ApartmentState.STA);
            sta.Start();
            sta.Join();
            if (uiTestErr != null) throw uiTestErr;
            AssertTrue("ThemeResources has ComboBox style", hasComboStyle);
            AssertTrue("ThemeResources has ComboBoxItem style", hasComboItemStyle);
            AssertTrue("GetInstalledSystemFonts count > 10 (" + sysFontCount + ")", sysFontCount > 10 && hasCommonFont);

            // 13. LaTeX -> Word UnicodeMath linear converter
            AssertEqual("Latex frac basic", "(a)/(b)", ChineseTypography.LatexToWordMathLinear(@"\frac{a}{b}"));
            string quad = ChineseTypography.LatexToWordMathLinear(@"\frac{-b \pm \sqrt{b^2 - 4ac}}{2a}");
            AssertTrue("Latex quadratic contains pm, sqrt, /(2a)", quad.Contains("\u00B1") && quad.Contains("\u221A(b^2 - 4ac)") && quad.EndsWith("/(2a)"));
            AssertEqual("Latex sum", "\u2211_(i=1)^(n) x_i", ChineseTypography.LatexToWordMathLinear(@"\sum_{i=1}^{n} x_i"));
            AssertEqual("Latex int", "\u222B_(0)^(\u221E) e^(-x^2) dx", ChineseTypography.LatexToWordMathLinear(@"\int_{0}^{\infty} e^{-x^2} dx"));
            AssertEqual("Latex greek & rel", "\u03B1 + \u03B2 \u2264 \u03B3 \u2260 0", ChineseTypography.LatexToWordMathLinear(@"\alpha + \beta \leq \gamma \neq 0"));
            AssertEqual("Latex matrix", "(\u25A0(a&b@c&d))", ChineseTypography.LatexToWordMathLinear(@"\begin{pmatrix} a & b \\ c & d \end{pmatrix}"));
            AssertEqual("Latex strip $$", "E=mc^2", ChineseTypography.LatexToWordMathLinear(@"$$E=mc^2$$"));
            AssertEqual("Latex plain preserve", "E=mc^2", ChineseTypography.LatexToWordMathLinear("E=mc^2"));
            AssertEqual("Latex nth root", "\u221A(3&x+1)", ChineseTypography.LatexToWordMathLinear(@"\sqrt[3]{x+1}"));
            AssertEqual("Latex strip placeholder", "(a)/()", ChineseTypography.LatexToWordMathLinear(@"\frac{a}{\u25A1}".Replace(@"\u25A1", "\u25A1")));
            AssertEqual("Latex cases", "{\u25A0(x^2&x \u2265 0@-x&x < 0)", ChineseTypography.LatexToWordMathLinear(@"\begin{cases} x^2 & x \geq 0 \\ -x & x < 0 \end{cases}"));

            // 14. MathPreviewRenderer STA WPF rendering smoke tests
            Exception mathUiErr = null;
            bool mathAllOk = true;
            System.Threading.Thread mathSta = new System.Threading.Thread(delegate()
            {
                try
                {
                    string[] samples = new string[]
                    {
                        "",
                        @"x = \frac{-b \pm \sqrt{b^2 - 4ac}}{2a}",
                        @"\sqrt[3]{x_{i}^{2} + 1}",
                        @"\sum_{i=1}^{n} x_i + \int_{0}^{\infty} e^{-x^2} \, dx",
                        @"\begin{pmatrix} a & b \\ c & d \end{pmatrix}",
                        @"f(x) = \begin{cases} x^2 & x \geq 0 \\ -x & x < 0 \end{cases}",
                        @"\frac{" + "\u25A1" + "}{" + "\u25A1" + "}",
                        @"\frac{a+b" // malformed partial input while typing
                    };
                    for (int i = 0; i < samples.Length; i++)
                    {
                        System.Windows.UIElement el = MathPreviewRenderer.RenderPreview(samples[i], 20.0, 6);
                        if (el == null) mathAllOk = false;
                        else el.Measure(new System.Windows.Size(400, 200));
                    }
                }
                catch (Exception ex)
                {
                    mathUiErr = ex;
                }
            });
            mathSta.SetApartmentState(System.Threading.ApartmentState.STA);
            mathSta.Start();
            mathSta.Join();
            if (mathUiErr != null) throw mathUiErr;
            AssertTrue("MathPreviewRenderer renders all 8 samples safely", mathAllOk);

            // 15. InteractiveMathEditor AST & fraction-exit tests (fixes typing '=' outside fraction!)
            Exception edErr = null;
            string fracEqRes = "";
            string fracEmptyExitRes = "";
            string sqPlusRes = "";
            string sqrtPlusRes = "";
            string quadPresetRes = "";
            string defIntRes = "";
            string indefIntRes = "";
            System.Threading.Thread edSta = new System.Threading.Thread(delegate()
            {
                try
                {
                    InteractiveMathEditor ed = new InteractiveMathEditor();
                    ed.Clear();
                    ed.InsertFraction(false);
                    ed.InsertChar("a", "a", false, true);
                    ed.MoveDown();
                    ed.InsertChar("b", "b", false, true);
                    ed.MoveRight();
                    ed.InsertChar("=", "=", true, false);
                    ed.InsertChar("c", "c", false, true);
                    fracEqRes = ed.ToWordLinear();

                    ed.Clear();
                    ed.InsertFraction(false);
                    ed.ExitToOuterRight();
                    ed.InsertChar("=", "=", true, false);
                    ed.InsertChar("1", "1", false, false);
                    fracEmptyExitRes = ed.ToWordLinear();

                    ed.Clear();
                    ed.InsertChar("x", "x", false, true);
                    ed.InsertScript(true, false, "2");
                    ed.InsertChar("+", "+", true, false);
                    ed.InsertChar("1", "1", false, false);
                    sqPlusRes = ed.ToWordLinear();

                    ed.Clear();
                    ed.InsertSqrt(false);
                    ed.InsertChar("2", "2", false, false);
                    ed.MoveRight();
                    ed.InsertChar("+", "+", true, false);
                    ed.InsertChar("1", "1", false, false);
                    sqrtPlusRes = ed.ToWordLinear();

                    ed.Clear();
                    ed.InsertBigOp("\u222B", "\u222B", true, true, null, null);
                    ed.InsertChar("a", "a", false, true);
                    ed.MoveUp();
                    ed.InsertChar("b", "b", false, true);
                    ed.MoveRight();
                    ed.InsertChar("x", "x", false, true);
                    defIntRes = ed.ToWordLinear();

                    ed.Clear();
                    ed.InsertBigOp("\u222B", "\u222B", false, false, null, null);
                    ed.InsertChar("x", "x", false, true);
                    indefIntRes = ed.ToWordLinear();

                    ed.LoadPreset("quadratic");
                    quadPresetRes = ed.ToWordLinear();
                }
                catch (Exception ex)
                {
                    edErr = ex;
                }
            });
            edSta.SetApartmentState(System.Threading.ApartmentState.STA);
            edSta.Start();
            edSta.Join();
            if (edErr != null) throw edErr;
            AssertEqual("InteractiveMathEditor frac + '=' outside", "(a)/(b) = c", fracEqRes);
            AssertEqual("InteractiveMathEditor empty frac ExitToOuterRight + '='", "()/() = 1", fracEmptyExitRes);
            AssertEqual("InteractiveMathEditor x² + 1", "x^(2) + 1", sqPlusRes);
            AssertEqual("InteractiveMathEditor sqrt(2) + 1", "\u221A(2) + 1", sqrtPlusRes);
            AssertEqual("InteractiveMathEditor definite integral empty limits", "\u222B_(a)^(b) x", defIntRes);
            AssertEqual("InteractiveMathEditor indefinite integral no limits", "\u222B x", indefIntRes);
            AssertTrue("InteractiveMathEditor quadratic preset valid", quadPresetRes.Contains("\u00B1") && quadPresetRes.Contains("\u221A("));

            // 16. Whole-block deletion (Image 1 & 2 bugs) + Undo/Redo
            Exception edBugErr = null;
            bool orphanDeleted = false;
            bool nestedIntDeleted = false;
            string undoAfterClear = "";
            string undoOneMore = "";
            string redoBack = "";
            System.Threading.Thread edBugSta = new System.Threading.Thread(delegate()
            {
                try
                {
                    InteractiveMathEditor ed = new InteractiveMathEditor();
                    // Scenario 1: e^(-x^2) -> move into Base, delete 'e' -> orphaned [□]^(-x^(2)) -> 2x Backspace deletes whole block!
                    ed.Clear();
                    ed.InsertChar("e", "e", false, true);
                    ed.InsertScript(true, false, null);
                    ed.InsertChar("\u2212", "-", true, false);
                    ed.InsertChar("x", "x", false, true);
                    ed.InsertScript(true, false, null);
                    ed.InsertChar("2", "2", false, false);
                    ed.MoveLeft(); // e^(-x^(|2))
                    ed.MoveLeft(); // e^(-|x^(2))
                    ed.MoveLeft(); // e^(|-x^(2))
                    ed.MoveLeft(); // |e^(-x^(2))
                    ed.MoveRight(); // enters Base -> |e
                    ed.MoveRight(); // e|
                    ed.Backspace(); // deletes 'e' -> [□]^(-x^(2)) with cursor at Base index 0
                    ed.Backspace(); // highlights whole orphaned [□]^(-x^(2)) block
                    ed.Backspace(); // deletes whole block completely!
                    orphanDeleted = ed.IsEmpty;

                    // Scenario 2: definite integral with indefinite integral inside Lower limit
                    ed.Clear();
                    ed.InsertBigOp("\u222B", "\u222B", true, true, null, null);
                    ed.InsertBigOp("\u222B", "\u222B", false, false, null, null);
                    ed.Backspace(); // deletes inner indefinite ∫ immediately!
                    ed.Backspace(); // highlights outer ∫_□^□
                    ed.Backspace(); // deletes outer ∫_□^□ completely!
                    nestedIntDeleted = ed.IsEmpty;

                    // Scenario 3: Undo & Redo
                    ed.Clear();
                    ed.ClearHistory();
                    ed.InsertChar("x", "x", false, true);
                    ed.InsertChar("=", "=", true, false);
                    ed.InsertChar("1", "1", false, false);
                    ed.Clear();
                    ed.Undo();
                    undoAfterClear = ed.ToWordLinear();
                    ed.Undo();
                    undoOneMore = ed.ToWordLinear();
                    ed.Redo();
                    redoBack = ed.ToWordLinear();
                }
                catch (Exception ex)
                {
                    edBugErr = ex;
                }
            });
            edBugSta.SetApartmentState(System.Threading.ApartmentState.STA);
            edBugSta.Start();
            edBugSta.Join();
            if (edBugErr != null) throw edBugErr;
            AssertTrue("Orphaned [□]^(-x^2) whole-block deletion", orphanDeleted);
            AssertTrue("Nested ∫ inside lower limit deletion", nestedIntDeleted);
            AssertEqual("Undo after Clear restores formula", "x = 1", undoAfterClear);
            AssertEqual("Undo one more step", "x =", undoOneMore);
            AssertEqual("Redo restores character", "x = 1", redoBack);

            // 17. Template spacing-before recognition (w:before & w:beforeLines) + TOC presets
            string tmpSpDocx = Path.Combine(Path.GetTempPath(), "wc_sp_test_" + Guid.NewGuid().ToString("N") + ".docx");
            try
            {
                using (ZipArchive zip = ZipFile.Open(tmpSpDocx, ZipArchiveMode.Create))
                {
                    ZipArchiveEntry stEntry = zip.CreateEntry("word/styles.xml");
                    using (StreamWriter sw = new StreamWriter(stEntry.Open()))
                    {
                        sw.Write(@"<?xml version=""1.0"" encoding=""UTF-8""?>
<w:styles xmlns:w=""http://schemas.openxmlformats.org/wordprocessingml/2006/main"">
  <w:style w:type=""paragraph"" w:styleId=""Heading1"">
    <w:name w:val=""heading 1""/>
    <w:rPr><w:sz w:val=""32""/></w:rPr>
    <w:pPr><w:spacing w:before=""360"" w:after=""120""/></w:pPr>
  </w:style>
  <w:style w:type=""paragraph"" w:styleId=""Heading2"">
    <w:name w:val=""heading 2""/>
    <w:rPr><w:sz w:val=""28""/></w:rPr>
    <w:pPr><w:spacing w:beforeLines=""50"" w:afterLines=""25""/></w:pPr>
  </w:style>
</w:styles>");
                    }
                }
                DocumentTemplate spTpl = TemplateParser.ParseDocxTemplate(tmpSpDocx);
                AssertTrue("TemplateParser w:before=360 -> 18pt", Math.Abs(spTpl.Heading1.SpaceBeforePt - 18.0) < 0.1);
                AssertTrue("TemplateParser w:after=120 -> 6pt", Math.Abs(spTpl.Heading1.SpaceAfterPt - 6.0) < 0.1);
                AssertTrue("TemplateParser w:beforeLines=50 -> 7pt (14pt*0.5)", Math.Abs(spTpl.Heading2.SpaceBeforePt - 7.0) < 0.2);
                AssertTrue("StyleRuleSpec.ToSummary includes 段前", spTpl.Heading1.ToSummary().Contains("段前18磅"));
            }
            finally
            {
                if (File.Exists(tmpSpDocx)) File.Delete(tmpSpDocx);
            }
            AssertTrue("GetBuiltInTocTemplates count == 3", TemplateParser.GetBuiltInTocTemplates().Count == 3);

            // 18. CoverBlockSpec, HeaderFooterSpec, InlineTabSegment defaults & ruler clamping
            CoverBlockSpec cbDef = new CoverBlockSpec();
            AssertTrue("CoverBlockSpec default LeftOffsetCm < 0", cbDef.LeftOffsetCm < 0);
            AssertTrue("CoverBlockSpec default LabelWidthCm == 0", cbDef.LabelWidthCm == 0.0);

            HeaderFooterSpec hfDef = new HeaderFooterSpec();
            AssertTrue("HeaderFooterSpec default ExcludeCoverPageNumber false", !hfDef.ExcludeCoverPageNumber);
            AssertEqual("HeaderFooterSpec default LogoPosition left", "left", hfDef.LogoPosition);
            AssertTrue("HeaderFooterSpec default LogoHeightCm == 1.0", Math.Abs(hfDef.LogoHeightCm - 1.0) < 0.001);

            double rx1 = -2.0, rx2 = -1.0, rx3 = 20.0;
            CoverRulerWindow.ClampCoverRuler(ref rx1, ref rx2, ref rx3, 14.65);
            AssertTrue("ClampCoverRuler X1 >= 0", rx1 >= 0.0);
            AssertTrue("ClampCoverRuler X2 - X1 >= 1.5", rx2 - rx1 >= 1.49);
            AssertTrue("ClampCoverRuler X3 - X2 >= 2.0", rx3 - rx2 >= 1.99);
            AssertTrue("ClampCoverRuler X3 <= 14.65", rx3 <= 14.65);

            List<InlineTabSegment> tabList = new List<InlineTabSegment>();
            tabList.Add(new InlineTabSegment("A", 0.2, ""));
            tabList.Add(new InlineTabSegment("B", 0.4, ""));
            tabList.Add(new InlineTabSegment("C", 18.0, ""));
            CoverRulerWindow.ClampTabStops(tabList, 14.65);
            AssertTrue("ClampTabStops seg0 >= 1.0", tabList[0].EndCm >= 1.0);
            AssertTrue("ClampTabStops ascending gap 0->1", tabList[1].EndCm - tabList[0].EndCm >= 0.79);
            AssertTrue("ClampTabStops ascending gap 1->2", tabList[2].EndCm - tabList[1].EndCm >= 0.79);
            AssertTrue("ClampTabStops ceiling <= 14.65", tabList[2].EndCm <= 14.65);

            double leftCmNeg = -1.5;
            List<InlineTabSegment> tabLeftTest = new List<InlineTabSegment>();
            tabLeftTest.Add(new InlineTabSegment("姓名：", 1.2, ""));
            tabLeftTest.Add(new InlineTabSegment("学号：", 5.0, ""));
            CoverRulerWindow.ClampTabStops(ref leftCmNeg, tabLeftTest, 14.65);
            AssertTrue("ClampTabStops negative left -> 0", leftCmNeg == 0.0);

            double leftCmPush = 4.0;
            List<InlineTabSegment> tabPushTest = new List<InlineTabSegment>();
            tabPushTest.Add(new InlineTabSegment("姓名：", 3.0, ""));
            tabPushTest.Add(new InlineTabSegment("学号：", 4.2, ""));
            CoverRulerWindow.ClampTabStops(ref leftCmPush, tabPushTest, 14.65);
            AssertTrue("ClampTabStops pushes seg0 >= left+1.0", tabPushTest[0].EndCm >= leftCmPush + 0.99);
            AssertTrue("ClampTabStops keeps seg1 >= seg0+0.8", tabPushTest[1].EndCm >= tabPushTest[0].EndCm + 0.79);

            double leftCmMax = 20.0;
            List<InlineTabSegment> tabMaxTest = new List<InlineTabSegment>();
            tabMaxTest.Add(new InlineTabSegment("姓名：", 2.0, ""));
            tabMaxTest.Add(new InlineTabSegment("学号：", 4.0, ""));
            CoverRulerWindow.ClampTabStops(ref leftCmMax, tabMaxTest, 14.65);
            AssertTrue("ClampTabStops caps left <= pageW-1.8", leftCmMax <= 14.65 - 1.79);
            AssertTrue("ClampTabStops max ceiling <= pageW", tabMaxTest[1].EndCm <= 14.65);

            Exception rulerErr = null;
            bool rulerCreated = false;
            System.Threading.Thread rulerSta = new System.Threading.Thread(delegate()
            {
                try
                {
                    CoverRulerWindow win0 = new CoverRulerWindow(14.65, 0, cbDef, null, null);
                    CoverRulerWindow win1 = new CoverRulerWindow(14.65, 1, cbDef, null, null);
                    rulerCreated = (win0 != null && win0.Width >= 600 && win1 != null && win1.Width >= 600);
                    win0.Close();
                    win1.Close();
                }
                catch (Exception ex)
                {
                    rulerErr = ex;
                }
            });
            rulerSta.SetApartmentState(System.Threading.ApartmentState.STA);
            rulerSta.Start();
            rulerSta.Join();
            if (rulerErr != null) throw rulerErr;
            AssertTrue("CoverRulerWindow STA instantiation succeeds (Mode 0 & Mode 1)", rulerCreated);

            // 19. ToUpperCase, MoveTabGroupLeft rigid translation & live-width ruler constructor
            AssertEqual("ToUpperCase basic", "HELLO WORD 123", ChineseTypography.ToUpperCase("hello Word 123"));

            double gLeft = 2.0;
            List<InlineTabSegment> gSegs = new List<InlineTabSegment>();
            gSegs.Add(new InlineTabSegment("", 4.2, "年"));
            gSegs.Add(new InlineTabSegment("", 6.1, "月"));
            gSegs.Add(new InlineTabSegment("", 9.5, "日"));
            CoverRulerWindow.MoveTabGroupLeft(ref gLeft, gSegs, 4.6, 14.65);
            AssertTrue("MoveTabGroupLeft shifts left -> 4.60", Math.Abs(gLeft - 4.6) < 0.01);
            AssertTrue("MoveTabGroupLeft preserves span 0", Math.Abs((gSegs[0].EndCm - gLeft) - 2.2) < 0.02);
            AssertTrue("MoveTabGroupLeft preserves span 2", Math.Abs((gSegs[2].EndCm - gLeft) - 7.5) < 0.02);

            CoverRulerWindow.MoveTabGroupLeft(ref gLeft, gSegs, 12.0, 14.65);
            AssertTrue("MoveTabGroupLeft caps at right margin", Math.Abs(gSegs[2].EndCm - 14.65) < 0.02);
            AssertTrue("MoveTabGroupLeft preserves total width against edge", Math.Abs((gSegs[2].EndCm - gLeft) - 7.5) < 0.02);

            Exception liveErr = null;
            bool liveOk = false;
            System.Threading.Thread liveSta = new System.Threading.Thread(delegate()
            {
                try
                {
                    CoverRulerWindow winLive = new CoverRulerWindow(delegate() { return 37.0; }, 1, cbDef, null, null);
                    liveOk = (winLive != null);
                    winLive.Close();
                }
                catch (Exception ex) { liveErr = ex; }
            });
            liveSta.SetApartmentState(System.Threading.ApartmentState.STA);
            liveSta.Start();
            liveSta.Join();
            if (liveErr != null) throw liveErr;
            AssertTrue("CoverRulerWindow live A3 landscape width ctor succeeds", liveOk);

            // 20. Fake citation parser & FakeCitationWindow STA instantiation
            List<int> fcNums;
            bool fcRange;
            AssertTrue("ParseFakeBib [1]", WordService.ParseFakeBibCitationSpec("[1]", out fcNums, out fcRange) && fcNums.Count == 1 && fcNums[0] == 1 && !fcRange);
            AssertTrue("ParseFakeBib [2,4]", WordService.ParseFakeBibCitationSpec("[2,4]", out fcNums, out fcRange) && fcNums.Count == 2 && fcNums[0] == 2 && fcNums[1] == 4 && !fcRange);
            AssertTrue("ParseFakeBib [1-3]", WordService.ParseFakeBibCitationSpec("[1-3]", out fcNums, out fcRange) && fcNums.Count == 2 && fcNums[0] == 1 && fcNums[1] == 3 && fcRange);
            AssertTrue("ParseFakeBib rejects [2024]", !WordService.ParseFakeBibCitationSpec("[2024]", out fcNums, out fcRange));
            AssertTrue("ParseFakeBib rejects [0]", !WordService.ParseFakeBibCitationSpec("[0]", out fcNums, out fcRange));
            AssertTrue("ParseFakeBib rejects [5-2]", !WordService.ParseFakeBibCitationSpec("[5-2]", out fcNums, out fcRange));
            AssertTrue("ParseFakeBib rejects [abc]", !WordService.ParseFakeBibCitationSpec("[abc]", out fcNums, out fcRange));

            Exception fcWinErr = null;
            bool fcWinOk = false;
            System.Threading.Thread fcSta = new System.Threading.Thread(delegate()
            {
                try
                {
                    FakeCitationItem sampleBib = new FakeCitationItem { Kind = "bib", RawText = "[1]", ContextPreview = "…实验[1]表明…", CanConvert = true, TargetPreview = "[1] 测试文献" };
                    AssertTrue("FakeCitationItem default TargetRangeStart == -1", sampleBib.TargetRangeStart == -1);
                    sampleBib.TargetRangeStart = 120;
                    List<FakeCitationItem> sampleItems = new List<FakeCitationItem>();
                    sampleItems.Add(sampleBib);
                    sampleItems.Add(new FakeCitationItem { Kind = "figure", RawText = "图1", ContextPreview = "…如图1所示…", CanConvert = false, TargetPreview = "未找到图 1" });
                    FakeCitationWindow win = new FakeCitationWindow(sampleItems, null, null, null, null, null);
                    fcWinOk = (win != null && win.Width >= 640);
                    win.Close();
                }
                catch (Exception ex) { fcWinErr = ex; }
            });
            fcSta.SetApartmentState(System.Threading.ApartmentState.STA);
            fcSta.Start();
            fcSta.Join();
            if (fcWinErr != null) throw fcWinErr;
            AssertTrue("FakeCitationWindow STA instantiation succeeds", fcWinOk);

            // 21. Complex figure/table/equation numbering normalization, resolution & equation parsing
            AssertEqual("NormalizeObjectNumberKey 4 - 1", "4-1", WordService.NormalizeObjectNumberKey("4 - 1"));
            AssertEqual("NormalizeObjectNumberKey 4–1 en-dash", "4-1", WordService.NormalizeObjectNumberKey("4–1"));
            AssertEqual("NormalizeObjectNumberKey 4.1", "4.1", WordService.NormalizeObjectNumberKey("4.1"));
            AssertEqual("NormalizeObjectNumberKey a-1", "A-1", WordService.NormalizeObjectNumberKey("a-1"));
            AssertEqual("NormalizeObjectNumberKey 4-1（a）", "4-1(A)", WordService.NormalizeObjectNumberKey("4-1（a）"));
            AssertEqual("NormalizeObjectNumberKey (4-1)", "4-1", WordService.NormalizeObjectNumberKey("(4-1)"));
            AssertEqual("NormalizeObjectNumberKey 图 4-1", "4-1", WordService.NormalizeObjectNumberKey("图 4-1"));

            Dictionary<string, string> mockMap = new Dictionary<string, string>();
            mockMap["4-1"] = "图 4-1";
            mockMap["A-1"] = "图 A-1";
            string resVal;
            string resKey;
            bool resSub;
            AssertTrue("TryResolve exact 4-1", WordService.TryResolveTargetObject("4-1", mockMap, out resVal, out resKey, out resSub) && resKey == "4-1" && !resSub);
            AssertTrue("TryResolve subfigure 4-1(a) -> 4-1", WordService.TryResolveTargetObject("4-1(a)", mockMap, out resVal, out resKey, out resSub) && resKey == "4-1" && resSub);
            AssertTrue("TryResolve separator 4.1 -> 4-1", WordService.TryResolveTargetObject("4.1", mockMap, out resVal, out resKey, out resSub) && resKey == "4-1" && !resSub);
            AssertTrue("TryResolve appendix a-1 -> A-1", WordService.TryResolveTargetObject("a-1", mockMap, out resVal, out resKey, out resSub) && resKey == "A-1" && !resSub);

            string eqRaw, eqNum, eqPre;
            AssertTrue("ExtractEq 式(4-1)", WordService.ExtractEquationFakeRef("式(4-1)如下", false, "", out eqRaw, out eqNum, out eqPre) && eqRaw == "式(4-1)" && eqNum == "4-1" && eqPre == "式");
            AssertTrue("ExtractEq 公式 4-1", WordService.ExtractEquationFakeRef("式 4-1表明", true, "公", out eqRaw, out eqNum, out eqPre) && eqRaw == "公式 4-1" && eqNum == "4-1" && eqPre == "公式");
            AssertTrue("ExtractEq 式 4.2", WordService.ExtractEquationFakeRef("式 4.2可知", false, "由", out eqRaw, out eqNum, out eqPre) && eqRaw == "式 4.2" && eqNum == "4.2" && eqPre == "式");
            AssertTrue("ExtractEq 方程(A-1)", WordService.ExtractEquationFakeRef("方程(A-1)求解", false, "", out eqRaw, out eqNum, out eqPre) && eqRaw == "方程(A-1)" && eqNum == "A-1" && eqPre == "方程");
            AssertTrue("ExtractEq Eq.(4-1)", WordService.ExtractEquationFakeRef("Eq.(4-1) gives", false, "", out eqRaw, out eqNum, out eqPre) && eqRaw == "Eq.(4-1)" && eqNum == "4-1" && eqPre == "Eq.");
            AssertTrue("ExtractEq rejects 方式1", !WordService.ExtractEquationFakeRef("式1用于", false, "方", out eqRaw, out eqNum, out eqPre));
            AssertTrue("ExtractEq rejects 模式2", !WordService.ExtractEquationFakeRef("式2切换", false, "模", out eqRaw, out eqNum, out eqPre));
            AssertTrue("ExtractEq rejects 格式1", !WordService.ExtractEquationFakeRef("式1输出", false, "格", out eqRaw, out eqNum, out eqPre));

            // 22. Per-document reference storage isolation (fixes cross-document leak bug)
            AssertTrue("IsPersistableDocumentKey real win path", TemplateParser.IsPersistableDocumentKey(@"D:\docs\paperA.docx"));
            AssertTrue("IsPersistableDocumentKey real posix path", TemplateParser.IsPersistableDocumentKey("/tmp/paperA.docx"));
            AssertTrue("IsPersistableDocumentKey rejects unsaved 文档1", !TemplateParser.IsPersistableDocumentKey("文档1"));
            AssertTrue("IsPersistableDocumentKey rejects unsaved Document1", !TemplateParser.IsPersistableDocumentKey("Document1"));
            AssertTrue("IsPersistableDocumentKey rejects empty", !TemplateParser.IsPersistableDocumentKey(""));

            string docAKey = @"D:\__wc_unit_test__\doc_alpha_" + Guid.NewGuid().ToString("N") + ".docx";
            string docBKey = @"D:\__wc_unit_test__\doc_beta_" + Guid.NewGuid().ToString("N") + ".docx";
            string fileA = TemplateParser.GetDocumentRefFilePath(docAKey);
            string fileB = TemplateParser.GetDocumentRefFilePath(docBKey);
            AssertTrue("GetDocumentRefFilePath distinct per doc", fileA.Length > 0 && fileB.Length > 0 && fileA != fileB);
            try
            {
                List<ReferenceItem> refsA = new List<ReferenceItem>();
                ReferenceItem ra = new ReferenceItem();
                ra.Id = "doc_a_ref_1";
                ra.Title = "文档A专属文献";
                ra.IsUserAdded = true;
                refsA.Add(ra);
                TemplateParser.SaveReferencesForDocument(docAKey, refsA);

                List<ReferenceItem> refsB = new List<ReferenceItem>();
                ReferenceItem rb = new ReferenceItem();
                rb.Id = "doc_b_ref_1";
                rb.Title = "文档B专属文献";
                rb.IsUserAdded = true;
                refsB.Add(rb);
                TemplateParser.SaveReferencesForDocument(docBKey, refsB);

                List<ReferenceItem> loadedA = TemplateParser.LoadReferencesForDocument(docAKey);
                List<ReferenceItem> loadedB = TemplateParser.LoadReferencesForDocument(docBKey);
                List<ReferenceItem> loadedUnsaved = TemplateParser.LoadReferencesForDocument("文档1");
                AssertTrue("Doc A loads only Doc A ref", loadedA.Count == 1 && loadedA[0].Id == "doc_a_ref_1");
                AssertTrue("Doc B loads only Doc B ref", loadedB.Count == 1 && loadedB[0].Id == "doc_b_ref_1");
                AssertTrue("Unsaved 文档1 loads empty", loadedUnsaved.Count == 0);

                // Saving empty list deletes per-doc draft file cleanly
                TemplateParser.SaveReferencesForDocument(docAKey, new List<ReferenceItem>());
                AssertTrue("Empty save removes Doc A draft file", !File.Exists(fileA));
                AssertTrue("Doc B draft file untouched", File.Exists(fileB));
            }
            finally
            {
                if (File.Exists(fileA)) File.Delete(fileA);
                if (File.Exists(fileB)) File.Delete(fileB);
            }

            // 23. Hierarchical sub-numbering engine (equations / figures / tables: 1-1, 1-2, ...)
            int pm, ps;
            AssertTrue("TryParseMainSubNumber (1-2)", WordService.TryParseMainSubNumber("(1-2)", out pm, out ps) && pm == 1 && ps == 2);
            AssertTrue("TryParseMainSubNumber 图 3-1", WordService.TryParseMainSubNumber("图 3-1", out pm, out ps) && pm == 3 && ps == 1);
            AssertTrue("TryParseMainSubNumber 表 2–4", WordService.TryParseMainSubNumber("表 2–4", out pm, out ps) && pm == 2 && ps == 4);
            AssertTrue("TryParseMainSubNumber rejects (1)", !WordService.TryParseMainSubNumber("(1)", out pm, out ps));

            List<string> hFlat = WordService.ComputeHierarchicalNumbers(new bool[] { false, false, false });
            AssertEqual("Hierarchical flat", "1,2,3", string.Join(",", hFlat.ToArray()));

            List<string> hSub2 = WordService.ComputeHierarchicalNumbers(new bool[] { false, true, false });
            AssertEqual("Hierarchical make idx1 child", "1-1,1-2,2", string.Join(",", hSub2.ToArray()));

            List<string> hSub3 = WordService.ComputeHierarchicalNumbers(new bool[] { false, true, true });
            AssertEqual("Hierarchical 3-item group", "1-1,1-2,1-3", string.Join(",", hSub3.ToArray()));

            List<string> hSplit = WordService.ComputeHierarchicalNumbers(new bool[] { false, false, true });
            AssertEqual("Hierarchical split at idx1", "1,2-1,2-2", string.Join(",", hSplit.ToArray()));

            bool[] inf1 = WordService.InferChildFlagsFromLabels(new List<string> { "(2-1)", "(2-2)", "(5)" });
            AssertEqual("Infer & renumber after delete", "1-1,1-2,2", string.Join(",", WordService.ComputeHierarchicalNumbers(inf1).ToArray()));

            bool[] infOrphan = WordService.InferChildFlagsFromLabels(new List<string> { "(1-1)", "(2)" });
            AssertEqual("Infer orphan collapses back to single", "1,2", string.Join(",", WordService.ComputeHierarchicalNumbers(infOrphan).ToArray()));

            // 24. Unified per-document asset pool persistence (Option A: refs + images + tables)
            string aDocA = @"D:\__wc_unit_test__\assets_alpha_" + Guid.NewGuid().ToString("N") + ".docx";
            string aDocB = @"D:\__wc_unit_test__\assets_beta_" + Guid.NewGuid().ToString("N") + ".docx";
            string aFileA = TemplateParser.GetDocumentAssetFilePath(aDocA);
            string aFileB = TemplateParser.GetDocumentAssetFilePath(aDocB);
            AssertTrue("GetDocumentAssetFilePath distinct per doc", aFileA.Length > 0 && aFileB.Length > 0 && aFileA != aFileB);
            AssertEqual("GetDocumentAssetFilePath empty for unsaved", "", TemplateParser.GetDocumentAssetFilePath("文档1"));
            try
            {
                DocumentAssetDrafts dA = new DocumentAssetDrafts();
                dA.ReferenceDrafts.Add(new ReferenceItem { Id = "r_a", Title = "Alpha Ref", IsUserAdded = true });
                dA.Images.Add(new ImageAssetItem { Id = "img_a", FilePath = @"C:\img\a.png", Caption = "Alpha 图", WidthCm = 12.5 });
                TableAssetItem tA = new TableAssetItem { Id = "tbl_a", Caption = "Alpha 表", Headers = new string[] { "列1", "列2" } };
                tA.Rows.Add(new string[] { "1", "2" });
                dA.Tables.Add(tA);
                TemplateParser.SaveAssetDraftsForDocument(aDocA, dA);

                DocumentAssetDrafts dB = new DocumentAssetDrafts();
                dB.Images.Add(new ImageAssetItem { Id = "img_b", FilePath = @"C:\img\b.png", Caption = "Beta 图", WidthCm = 10.0 });
                TemplateParser.SaveAssetDraftsForDocument(aDocB, dB);

                DocumentAssetDrafts lA = TemplateParser.LoadAssetDraftsForDocument(aDocA);
                DocumentAssetDrafts lB = TemplateParser.LoadAssetDraftsForDocument(aDocB);
                DocumentAssetDrafts lU = TemplateParser.LoadAssetDraftsForDocument("文档1");
                AssertTrue("AssetDrafts A refs/imgs/tbls isolated", lA.ReferenceDrafts.Count == 1 && lA.Images.Count == 1 && lA.Tables.Count == 1 && lA.Images[0].Caption == "Alpha 图" && lA.Tables[0].Caption == "Alpha 表");
                AssertTrue("AssetDrafts B refs/imgs/tbls isolated", lB.ReferenceDrafts.Count == 0 && lB.Images.Count == 1 && lB.Tables.Count == 0 && lB.Images[0].Caption == "Beta 图");
                AssertTrue("AssetDrafts unsaved doc empty", lU.ReferenceDrafts.Count == 0 && lU.Images.Count == 0 && lU.Tables.Count == 0);

                // Empty save cleans up file cleanly
                TemplateParser.SaveAssetDraftsForDocument(aDocA, new DocumentAssetDrafts());
                AssertTrue("Empty AssetDrafts save deletes file A", !File.Exists(aFileA));
                AssertTrue("AssetDrafts file B untouched", File.Exists(aFileB));
            }
            finally
            {
                if (File.Exists(aFileA)) File.Delete(aFileA);
                if (File.Exists(aFileB)) File.Delete(aFileB);
            }

            // 25. Multi-feature caption classifier (fixes Screenshot 2 body-paragraph misidentification) + CitationAuditWindow STA test
            int clScore;
            string clReason;
            string shot2Body = "图 3-2 取三目标存档的三个时刻，横轴截取初报点所在的东部海域，色标保持不变。图中橙点表示各未发现目标的后验均值。它们不一定落在颜色最深的位置，因为均值同时受周围各格概率质量的影响。";
            AssertEqual("Classifier Screenshot2 body -> body_ref", "body_ref",
                WordService.ClassifyCaptionCandidate(shot2Body, "figure", false, true, false, true, false, false, out clScore, out clReason));
            AssertEqual("Classifier real centered fig caption -> caption", "caption",
                WordService.ClassifyCaptionCandidate("图 3-2 目标依次确认后未发现目标的合成概率图", "figure", true, false, true, false, false, false, out clScore, out clReason));
            AssertEqual("Classifier real table caption -> caption", "caption",
                WordService.ClassifyCaptionCandidate("表 1 实验结果对比", "table", true, false, false, false, false, true, out clScore, out clReason));
            AssertEqual("Classifier table prose ref -> body_ref", "body_ref",
                WordService.ClassifyCaptionCandidate("表 2-1 给出了不同参数下的对比结果。", "table", false, false, false, true, false, false, out clScore, out clReason));
            AssertEqual("Classifier borderline orphan -> ambiguous", "ambiguous",
                WordService.ClassifyCaptionCandidate("图 2 实验数据对比", "figure", false, false, false, false, false, false, out clScore, out clReason));

            Exception audErr = null;
            bool audOk = false;
            System.Threading.Thread audSta = new System.Threading.Thread(delegate()
            {
                try
                {
                    List<CitationAuditItem> aItems = new List<CitationAuditItem>();
                    aItems.Add(new CitationAuditItem { Kind = "figure", DetectedRole = "target", ConfirmedRole = "target", IsSuspicious = true, SuspiciousReason = "未检测到相邻图片", RawText = "图 2", OriginalNumber = "2", ConfirmedNumber = "2", ContextPreview = "图 2 实验数据对比", LabelStart = 10, LabelEnd = 13 });
                    aItems.Add(new CitationAuditItem { Kind = "figure", DetectedRole = "citation", ConfirmedRole = "citation", RawText = "图 3-2", OriginalNumber = "3-2", ConfirmedNumber = "3-2", ContextPreview = shot2Body, TargetPreview = "图 3-2 目标依次确认后未发现目标的合成概率图", CanConvert = true, TargetRangeStart = 200 });
                    CitationAuditWindow aw = new CitationAuditWindow(aItems, null, null, null, null);
                    audOk = (aw != null && aw.Width >= 700);
                    aw.Close();
                }
                catch (Exception ex) { audErr = ex; }
            });
            audSta.SetApartmentState(System.Threading.ApartmentState.STA);
            audSta.Start();
            audSta.Join();
            if (audErr != null) throw audErr;
            AssertTrue("CitationAuditWindow STA instantiation succeeds", audOk);

            // 26. Word non-breaking hyphen (\x1E) & Unicode dashes + InferAuditSelectionMeta + 7-arg CitationAuditWindow
            AssertEqual("NormalizeObjectNumberKey 表 6\\x1E5", "6-5", WordService.NormalizeObjectNumberKey("表 6\u001E5"));
            AssertEqual("NormalizeObjectNumberKey (4\\u20111)", "4-1", WordService.NormalizeObjectNumberKey("(4\u20111)"));
            AssertEqual("NormalizeObjectNumberKey 图 3\\u20102", "3-2", WordService.NormalizeObjectNumberKey("图 3\u20102"));
            AssertEqual("NormalizeObjectNumberKey 表 2\\u20124", "2-4", WordService.NormalizeObjectNumberKey("表 2\u20124"));
            AssertTrue("TryParseMainSubNumber 表 6\\x1E5", WordService.TryParseMainSubNumber("表 6\u001E5", out pm, out ps) && pm == 6 && ps == 5);
            AssertTrue("TryParseMainSubNumber (4\\u20111)", WordService.TryParseMainSubNumber("(4\u20111)", out pm, out ps) && pm == 4 && ps == 1);

            string mKind, mNum, mEqPre;
            List<int> mBib;
            bool mRange;
            WordService.InferAuditSelectionMeta("表 6\u001E5", "figure", out mKind, out mNum, out mEqPre, out mBib, out mRange);
            AssertTrue("InferMeta 表 6\\x1E5", mKind == "table" && mNum == "6-5");
            WordService.InferAuditSelectionMeta("图 3-2", "table", out mKind, out mNum, out mEqPre, out mBib, out mRange);
            AssertTrue("InferMeta 图 3-2", mKind == "figure" && mNum == "3-2");
            WordService.InferAuditSelectionMeta("式(4-1)", "figure", out mKind, out mNum, out mEqPre, out mBib, out mRange);
            AssertTrue("InferMeta 式(4-1)", mKind == "equation" && mNum == "4-1" && mEqPre == "式");
            WordService.InferAuditSelectionMeta("(1-2)", "figure", out mKind, out mNum, out mEqPre, out mBib, out mRange);
            AssertTrue("InferMeta (1-2)", mKind == "equation" && mNum == "1-2" && mEqPre == "");
            WordService.InferAuditSelectionMeta("[1-3]", "figure", out mKind, out mNum, out mEqPre, out mBib, out mRange);
            AssertTrue("InferMeta [1-3]", mKind == "bib" && mRange && mBib.Count == 2);
            WordService.InferAuditSelectionMeta("S1", "table", out mKind, out mNum, out mEqPre, out mBib, out mRange);
            AssertTrue("InferMeta custom S1 keeps defaultKind", mKind == "table" && mNum == "S1");

            Exception aud7Err = null;
            bool aud7Ok = false;
            System.Threading.Thread aud7Sta = new System.Threading.Thread(delegate()
            {
                try
                {
                    List<CitationAuditItem> items7 = new List<CitationAuditItem>();
                    items7.Add(new CitationAuditItem { Kind = "table", DetectedRole = "target", ConfirmedRole = "target", IsUserConfirmed = false, RawText = "表 6-5", OriginalNumber = "6-5", ConfirmedNumber = "6-5", LabelStart = 5, LabelEnd = 10 });
                    items7.Add(new CitationAuditItem { Kind = "table", DetectedRole = "citation", ConfirmedRole = "citation", IsUserConfirmed = true, IsManual = true, RawText = "附表 Alpha", OriginalNumber = "6-5", ConfirmedNumber = "6-5", RangeStart = 30, RangeEnd = 38, LabelStart = 30, LabelEnd = 38 });
                    CitationAuditWindow aw7 = new CitationAuditWindow(items7, null, null, null, null,
                        delegate(string role) { return new CitationAuditItem { IsManual = true, ConfirmedRole = role }; },
                        delegate(CitationAuditItem it) { });
                    aud7Ok = (aw7 != null && aw7.Width >= 800 && items7[1].CanConvert);
                    aw7.Close();
                }
                catch (Exception ex) { aud7Err = ex; }
            });
            aud7Sta.SetApartmentState(System.Threading.ApartmentState.STA);
            aud7Sta.Start();
            aud7Sta.Join();
            if (aud7Err != null) throw aud7Err;
            AssertTrue("CitationAuditWindow 7-arg live match & STA ok", aud7Ok);

            // 27. UserSettings persistence (Beta auto citation audit defaults OFF) + FindMatchingAuditItem + fast MainPanel lazy-tab STA check
            string settingsFile = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData), "WordCraft", "settings.json");
            bool hadSettings = File.Exists(settingsFile);
            byte[] settingsBackup = hadSettings ? File.ReadAllBytes(settingsFile) : null;
            try
            {
                if (File.Exists(settingsFile)) File.Delete(settingsFile);
                UserSettings defSt = TemplateParser.LoadUserSettings();
                AssertTrue("UserSettings default AutoCitationAuditEnabled == false", !defSt.AutoCitationAuditEnabled);
                defSt.AutoCitationAuditEnabled = true;
                TemplateParser.SaveUserSettings(defSt);
                UserSettings reloaded = TemplateParser.LoadUserSettings();
                AssertTrue("UserSettings round-trip true", reloaded.AutoCitationAuditEnabled);
            }
            finally
            {
                if (hadSettings) File.WriteAllBytes(settingsFile, settingsBackup);
                else if (File.Exists(settingsFile)) File.Delete(settingsFile);
            }

            List<CitationAuditItem> matchList = new List<CitationAuditItem>();
            CitationAuditItem mTgt = new CitationAuditItem { Kind = "table", DetectedRole = "target", ConfirmedRole = "target", RangeStart = 100, RangeEnd = 105, ParaStart = 100, ParaEnd = 125, RawText = "表 6-5" };
            CitationAuditItem mCite = new CitationAuditItem { Kind = "table", DetectedRole = "citation", ConfirmedRole = "citation", RangeStart = 200, RangeEnd = 205, ParaStart = 195, ParaEnd = 240, RawText = "表 6-5" };
            CitationAuditItem mDone = new CitationAuditItem { Kind = "figure", DetectedRole = "target", ConfirmedRole = "target", RangeStart = 300, RangeEnd = 303, ParaStart = 300, ParaEnd = 320, IsApplied = true };
            matchList.Add(mTgt);
            matchList.Add(mCite);
            matchList.Add(mDone);

            AssertTrue("FindMatchingAuditItem exact caret on target", CitationAuditWindow.FindMatchingAuditItem(matchList, 102, 102) == mTgt);
            AssertTrue("FindMatchingAuditItem exact caret on citation", CitationAuditWindow.FindMatchingAuditItem(matchList, 200, 205) == mCite);
            AssertTrue("FindMatchingAuditItem same-para fallback target", CitationAuditWindow.FindMatchingAuditItem(matchList, 118, 118) == mTgt);
            AssertTrue("FindMatchingAuditItem same-para fallback citation", CitationAuditWindow.FindMatchingAuditItem(matchList, 230, 230) == mCite);
            AssertTrue("FindMatchingAuditItem skips applied", CitationAuditWindow.FindMatchingAuditItem(matchList, 301, 301) == null);
            AssertTrue("FindMatchingAuditItem outside returns null", CitationAuditWindow.FindMatchingAuditItem(matchList, 50, 50) == null);

            Exception aud8Err = null;
            bool aud8Ok = false;
            bool mainLazyOk = false;
            long mainMs = 0;
            System.Threading.Thread aud8Sta = new System.Threading.Thread(delegate()
            {
                try
                {
                    CitationAuditWindow aw8 = new CitationAuditWindow(matchList, null, null, null, null, null, null, delegate() { return new int[] { 102, 102 }; });
                    aud8Ok = (aw8 != null && aw8.Width >= 900);
                    aw8.Close();

                    System.Diagnostics.Stopwatch sw = System.Diagnostics.Stopwatch.StartNew();
                    MainPanel mp = new MainPanel(new WordService(null));
                    sw.Stop();
                    mainMs = sw.ElapsedMilliseconds;
                    mainLazyOk = (mp != null);
                }
                catch (Exception ex) { aud8Err = ex; }
            });
            aud8Sta.SetApartmentState(System.Threading.ApartmentState.STA);
            aud8Sta.Start();
            aud8Sta.Join();
            if (aud8Err != null) throw aud8Err;
            AssertTrue("CitationAuditWindow 8-arg STA ok", aud8Ok);
            AssertTrue("MainPanel lazy-tab instantiation ok (" + mainMs + "ms)", mainLazyOk);

            Console.WriteLine("ALL TESTS PASSED");
            return 0;
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine(ex.ToString());
            return 1;
        }
    }
}
