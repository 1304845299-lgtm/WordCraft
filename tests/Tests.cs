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
