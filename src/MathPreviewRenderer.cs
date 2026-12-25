using System;
using System.Collections.Generic;
using System.Text;
using System.Text.RegularExpressions;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using System.Windows.Shapes;

namespace WordCraft
{
    /// <summary>
    /// Pure-WPF 2D mathematical expression preview renderer (Photomath-style WYSIWYG canvas).
    /// Renders LaTeX / UnicodeMath with real stacked fractions, radicals, limits, matrices,
    /// tall delimiters, scripts, and highlighted placeholder slots (□).
    /// Strictly C# 5 compatible.
    /// </summary>
    public static class MathPreviewRenderer
    {
        private static readonly FontFamily MathFont = new FontFamily("Cambria Math, STIX Two Math, Segoe UI Symbol, Times New Roman");
        private static readonly Brush InkBrush = new SolidColorBrush(Color.FromRgb(15, 23, 42));
        private static readonly Brush SlotBgBrush = new SolidColorBrush(Color.FromRgb(239, 246, 255));
        private static readonly Brush SlotBorderBrush = new SolidColorBrush(Color.FromRgb(147, 197, 253));
        private static readonly Brush ActiveSlotBgBrush = new SolidColorBrush(Color.FromRgb(219, 234, 254));
        private static readonly Brush ActiveSlotBorderBrush = new SolidColorBrush(Color.FromRgb(37, 99, 235));
        private static readonly Brush PlaceholderTextBrush = new SolidColorBrush(Color.FromRgb(148, 163, 184));

        private static readonly Dictionary<string, string> CmdGlyphs = BuildCmdGlyphs();
        private static readonly HashSet<string> BigOps = BuildBigOps();
        private static readonly HashSet<string> UprightFuncs = BuildUprightFuncs();

        private static Dictionary<string, string> BuildCmdGlyphs()
        {
            Dictionary<string, string> m = new Dictionary<string, string>(StringComparer.Ordinal);
            m["sum"] = "\u2211"; m["prod"] = "\u220F"; m["int"] = "\u222B"; m["iint"] = "\u222C";
            m["iiint"] = "\u222D"; m["oint"] = "\u222E"; m["partial"] = "\u2202"; m["nabla"] = "\u2207";
            m["infty"] = "\u221E"; m["pm"] = "\u00B1"; m["mp"] = "\u2213"; m["times"] = "\u00D7";
            m["div"] = "\u00F7"; m["cdot"] = "\u22C5"; m["leq"] = "\u2264"; m["le"] = "\u2264";
            m["geq"] = "\u2265"; m["ge"] = "\u2265"; m["neq"] = "\u2260"; m["ne"] = "\u2260";
            m["approx"] = "\u2248"; m["equiv"] = "\u2261"; m["sim"] = "\u223C"; m["propto"] = "\u221D";
            m["in"] = "\u2208"; m["notin"] = "\u2209"; m["subset"] = "\u2282"; m["subseteq"] = "\u2286";
            m["supset"] = "\u2283"; m["supseteq"] = "\u2287"; m["cup"] = "\u222A"; m["cap"] = "\u2229";
            m["emptyset"] = "\u2205"; m["forall"] = "\u2200"; m["exists"] = "\u2203";
            m["to"] = "\u2192"; m["rightarrow"] = "\u2192"; m["leftarrow"] = "\u2190";
            m["leftrightarrow"] = "\u2194"; m["Rightarrow"] = "\u21D2"; m["Leftarrow"] = "\u21D0";
            m["Leftrightarrow"] = "\u21D4"; m["cdots"] = "\u22EF"; m["dots"] = "\u2026";
            m["ldots"] = "\u2026"; m["degree"] = "\u00B0";
            m["alpha"] = "\u03B1"; m["beta"] = "\u03B2"; m["gamma"] = "\u03B3"; m["delta"] = "\u03B4";
            m["epsilon"] = "\u03B5"; m["varepsilon"] = "\u03B5"; m["zeta"] = "\u03B6"; m["eta"] = "\u03B7";
            m["theta"] = "\u03B8"; m["vartheta"] = "\u03D1"; m["iota"] = "\u03B9"; m["kappa"] = "\u03BA";
            m["lambda"] = "\u03BB"; m["mu"] = "\u03BC"; m["nu"] = "\u03BD"; m["xi"] = "\u03BE";
            m["omicron"] = "\u03BF"; m["pi"] = "\u03C0"; m["rho"] = "\u03C1"; m["varrho"] = "\u03F1";
            m["sigma"] = "\u03C3"; m["tau"] = "\u03C4"; m["upsilon"] = "\u03C5"; m["phi"] = "\u03C6";
            m["varphi"] = "\u03C6"; m["chi"] = "\u03C7"; m["psi"] = "\u03C8"; m["omega"] = "\u03C9";
            m["Gamma"] = "\u0393"; m["Delta"] = "\u0394"; m["Theta"] = "\u0398"; m["Lambda"] = "\u039B";
            m["Xi"] = "\u039E"; m["Pi"] = "\u03A0"; m["Sigma"] = "\u03A3"; m["Upsilon"] = "\u03A5";
            m["Phi"] = "\u03A6"; m["Psi"] = "\u03A8"; m["Omega"] = "\u03A9";
            m["sin"] = "sin"; m["cos"] = "cos"; m["tan"] = "tan"; m["cot"] = "cot";
            m["sec"] = "sec"; m["csc"] = "csc"; m["arcsin"] = "arcsin"; m["arccos"] = "arccos";
            m["arctan"] = "arctan"; m["sinh"] = "sinh"; m["cosh"] = "cosh"; m["tanh"] = "tanh";
            m["log"] = "log"; m["ln"] = "ln"; m["exp"] = "exp"; m["lim"] = "lim";
            m["max"] = "max"; m["min"] = "min"; m["sup"] = "sup"; m["inf"] = "inf";
            m["det"] = "det"; m["arg"] = "arg"; m["mod"] = "mod";
            return m;
        }

        private static HashSet<string> BuildBigOps()
        {
            return new HashSet<string>(new string[] { "sum", "prod", "int", "iint", "iiint", "oint", "lim" });
        }

        private static HashSet<string> BuildUprightFuncs()
        {
            return new HashSet<string>(new string[]
            {
                "sin", "cos", "tan", "cot", "sec", "csc", "arcsin", "arccos", "arctan",
                "sinh", "cosh", "tanh", "log", "ln", "exp", "lim", "max", "min", "sup", "inf", "det", "arg", "mod"
            });
        }

        private class RenderContext
        {
            public int ActiveSlotOrdinal;
            public int CurrentSlotOrdinal;
        }

        public static UIElement RenderPreview(string latex, double baseFontSize, int activeCaretIndex)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(latex))
                {
                    return new TextBlock
                    {
                        Text = "在此输入或点击下方按键构建公式…",
                        FontSize = Math.Max(12, baseFontSize * 0.7),
                        Foreground = PlaceholderTextBrush,
                        VerticalAlignment = VerticalAlignment.Center,
                        HorizontalAlignment = HorizontalAlignment.Center
                    };
                }

                string raw = latex.Trim();
                int offsetShift = 0;
                if (raw.Length >= 4 && raw.StartsWith("$$") && raw.EndsWith("$$"))
                {
                    raw = raw.Substring(2, raw.Length - 4);
                    offsetShift = 2;
                }
                else if (raw.Length >= 4 && raw.StartsWith("\\[") && raw.EndsWith("\\]"))
                {
                    raw = raw.Substring(2, raw.Length - 4);
                    offsetShift = 2;
                }
                else if (raw.Length >= 4 && raw.StartsWith("\\(") && raw.EndsWith("\\)"))
                {
                    raw = raw.Substring(2, raw.Length - 4);
                    offsetShift = 2;
                }
                else if (raw.Length >= 2 && raw.StartsWith("$") && raw.EndsWith("$"))
                {
                    raw = raw.Substring(1, raw.Length - 2);
                    offsetShift = 1;
                }

                RenderContext ctx = new RenderContext();
                ctx.ActiveSlotOrdinal = FindActiveSlotOrdinal(raw, activeCaretIndex - offsetShift);
                ctx.CurrentSlotOrdinal = 0;

                int pos = 0;
                UIElement visual = ParseSequence(raw, ref pos, baseFontSize, '\0', ctx, 0);
                if (visual == null)
                {
                    return FallbackText(raw, baseFontSize);
                }
                return visual;
            }
            catch
            {
                return FallbackText(latex ?? "", baseFontSize);
            }
        }

        private static int FindActiveSlotOrdinal(string s, int caret)
        {
            if (string.IsNullOrEmpty(s) || caret < 0) return -1;
            int ordinal = 0;
            for (int i = 0; i < s.Length; i++)
            {
                if (s[i] == '\u25A1')
                {
                    if (i == caret || i + 1 == caret) return ordinal;
                    ordinal++;
                }
            }
            return -1;
        }

        private static UIElement FallbackText(string text, double size)
        {
            return new TextBlock
            {
                Text = text,
                FontFamily = MathFont,
                FontSize = Math.Max(12, size * 0.85),
                Foreground = InkBrush,
                TextWrapping = TextWrapping.Wrap,
                VerticalAlignment = VerticalAlignment.Center,
                HorizontalAlignment = HorizontalAlignment.Center
            };
        }

        private static UIElement MakeSlotBox(double fontSize, bool isActive)
        {
            double w = Math.Max(11, fontSize * 0.68);
            double h = Math.Max(14, fontSize * 0.90);
            Border b = new Border
            {
                Width = w,
                Height = h,
                CornerRadius = new CornerRadius(3),
                Background = isActive ? ActiveSlotBgBrush : SlotBgBrush,
                BorderBrush = isActive ? ActiveSlotBorderBrush : SlotBorderBrush,
                BorderThickness = new Thickness(isActive ? 1.6 : 1.0),
                Margin = new Thickness(1.5, 0, 1.5, 0),
                VerticalAlignment = VerticalAlignment.Center
            };
            return b;
        }

        private static TextBlock MakeTextRun(string text, double fontSize, bool italic, bool padSides)
        {
            return new TextBlock
            {
                Text = text,
                FontFamily = MathFont,
                FontSize = Math.Max(8.5, fontSize),
                FontStyle = italic ? FontStyles.Italic : FontStyles.Normal,
                Foreground = InkBrush,
                VerticalAlignment = VerticalAlignment.Center,
                Margin = padSides ? new Thickness(2.5, 0, 2.5, 0) : new Thickness(0)
            };
        }

        private static UIElement ParseSequence(string s, ref int pos, double fontSize, char stopChar, RenderContext ctx, int depth)
        {
            if (depth > 14) return MakeTextRun("…", fontSize, false, false);
            List<UIElement> items = new List<UIElement>();

            while (pos < s.Length)
            {
                char ch = s[pos];
                if (stopChar != '\0' && ch == stopChar)
                {
                    pos++;
                    break;
                }
                if (char.IsWhiteSpace(ch))
                {
                    pos++;
                    continue;
                }
                // Check \right delimiter stop
                if (stopChar == 'R' && ch == '\\' && pos + 6 <= s.Length && string.Compare(s, pos, "\\right", 0, 6, StringComparison.Ordinal) == 0)
                {
                    break;
                }

                UIElement baseEl = ParseAtom(s, ref pos, fontSize, ctx, depth);
                if (baseEl == null) continue;

                // Check for postfix subscript/superscript (supports both x_i^2 and x^2_i)
                UIElement subEl = null;
                UIElement supEl = null;
                bool isBigOp = (baseEl is FrameworkElement && Convert.ToString(((FrameworkElement)baseEl).Tag) == "BIGOP");

                while (pos < s.Length)
                {
                    int saved = pos;
                    while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
                    if (pos < s.Length && s[pos] == '_')
                    {
                        pos++;
                        subEl = ParseScriptArg(s, ref pos, fontSize * (isBigOp ? 0.64 : 0.68), ctx, depth + 1);
                    }
                    else if (pos < s.Length && s[pos] == '^')
                    {
                        pos++;
                        supEl = ParseScriptArg(s, ref pos, fontSize * (isBigOp ? 0.64 : 0.68), ctx, depth + 1);
                    }
                    else
                    {
                        pos = saved;
                        break;
                    }
                }

                if (subEl != null || supEl != null)
                {
                    if (isBigOp)
                    {
                        items.Add(BuildBigOpStack(baseEl, subEl, supEl));
                    }
                    else
                    {
                        items.Add(BuildScriptGroup(baseEl, subEl, supEl, fontSize));
                    }
                }
                else
                {
                    items.Add(baseEl);
                }
            }

            if (items.Count == 0) return new Border { Width = 2, Height = Math.Max(8, fontSize * 0.5) };
            if (items.Count == 1) return items[0];

            StackPanel row = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                VerticalAlignment = VerticalAlignment.Center
            };
            for (int i = 0; i < items.Count; i++)
            {
                row.Children.Add(items[i]);
            }
            return row;
        }

        private static UIElement ParseScriptArg(string s, ref int pos, double fontSize, RenderContext ctx, int depth)
        {
            while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
            if (pos >= s.Length) return MakeSlotBox(fontSize, false);
            if (s[pos] == '{')
            {
                pos++;
                return ParseSequence(s, ref pos, fontSize, '}', ctx, depth);
            }
            return ParseAtom(s, ref pos, fontSize, ctx, depth);
        }

        private static UIElement ParseAtom(string s, ref int pos, double fontSize, RenderContext ctx, int depth)
        {
            while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
            if (pos >= s.Length) return null;

            char ch = s[pos];
            if (ch == '\u25A1')
            {
                pos++;
                bool active = (ctx.CurrentSlotOrdinal == ctx.ActiveSlotOrdinal);
                ctx.CurrentSlotOrdinal++;
                return MakeSlotBox(fontSize, active);
            }
            if (ch == '{')
            {
                pos++;
                return ParseSequence(s, ref pos, fontSize, '}', ctx, depth + 1);
            }
            if (ch == '\\')
            {
                return ParseCommand(s, ref pos, fontSize, ctx, depth);
            }
            if (ch == '+' || ch == '-' || ch == '=' || ch == '<' || ch == '>' || ch == ',')
            {
                pos++;
                string glyph = ch == '-' ? "\u2212" : ch.ToString();
                return MakeTextRun(glyph, fontSize, false, ch != ',');
            }
            if (ch == '(' || ch == ')' || ch == '[' || ch == ']' || ch == '|')
            {
                pos++;
                return MakeTextRun(ch.ToString(), fontSize, false, false);
            }
            if (char.IsDigit(ch))
            {
                int start = pos;
                while (pos < s.Length && (char.IsDigit(s[pos]) || s[pos] == '.')) pos++;
                return MakeTextRun(s.Substring(start, pos - start), fontSize, false, false);
            }
            if ((ch >= 'a' && ch <= 'z') || (ch >= 'A' && ch <= 'Z'))
            {
                pos++;
                return MakeTextRun(ch.ToString(), fontSize, true, false);
            }
            pos++;
            return MakeTextRun(ch.ToString(), fontSize, false, false);
        }

        private static UIElement ParseCommand(string s, ref int pos, double fontSize, RenderContext ctx, int depth)
        {
            pos++; // skip '\'
            if (pos >= s.Length) return MakeTextRun("\\", fontSize, false, false);

            char first = s[pos];
            if (first == ',' || first == ';' || first == ' ' || first == '!')
            {
                pos++;
                return new Border { Width = Math.Max(3, fontSize * 0.22) };
            }
            if (first == '{' || first == '}')
            {
                pos++;
                return MakeTextRun(first.ToString(), fontSize, false, false);
            }
            if (first == '\\')
            {
                pos++;
                return MakeTextRun(" ", fontSize, false, false);
            }

            int start = pos;
            while (pos < s.Length && char.IsLetter(s[pos])) pos++;
            string cmd = s.Substring(start, pos - start);

            if (cmd == "frac" || cmd == "dfrac" || cmd == "tfrac")
            {
                double subSize = Math.Max(9.0, fontSize * 0.84);
                UIElement num = ParseScriptArg(s, ref pos, subSize, ctx, depth + 1);
                UIElement den = ParseScriptArg(s, ref pos, subSize, ctx, depth + 1);
                return BuildFraction(num, den, fontSize);
            }
            if (cmd == "sqrt")
            {
                UIElement deg = null;
                int saved = pos;
                while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
                if (pos < s.Length && s[pos] == '[')
                {
                    pos++;
                    deg = ParseSequence(s, ref pos, Math.Max(8.0, fontSize * 0.56), ']', ctx, depth + 1);
                }
                else
                {
                    pos = saved;
                }
                UIElement rad = ParseScriptArg(s, ref pos, fontSize * 0.94, ctx, depth + 1);
                return BuildRadical(deg, rad, fontSize);
            }
            if (cmd == "text" || cmd == "mathrm" || cmd == "mathbf" || cmd == "mathit" || cmd == "operatorname")
            {
                while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
                if (pos < s.Length && s[pos] == '{')
                {
                    int close = FindMatchingBrace(s, pos);
                    if (close > pos)
                    {
                        string inner = s.Substring(pos + 1, close - pos - 1);
                        pos = close + 1;
                        return MakeTextRun(inner, fontSize, false, true);
                    }
                }
                return MakeTextRun("", fontSize, false, false);
            }
            if (cmd == "quad" || cmd == "qquad")
            {
                return new Border { Width = fontSize * (cmd == "qquad" ? 1.2 : 0.65) };
            }
            if (cmd == "left")
            {
                string openD = ReadDelimiterToken(s, ref pos);
                UIElement body = ParseSequence(s, ref pos, fontSize, 'R', ctx, depth + 1);
                string closeD = "";
                if (pos + 6 <= s.Length && string.Compare(s, pos, "\\right", 0, 6, StringComparison.Ordinal) == 0)
                {
                    pos += 6;
                    closeD = ReadDelimiterToken(s, ref pos);
                }
                return BuildDelimited(openD, body, closeD, fontSize);
            }
            if (cmd == "right")
            {
                ReadDelimiterToken(s, ref pos);
                return new Border { Width = 1 };
            }
            if (cmd == "begin")
            {
                string env = ReadSimpleBraceText(s, ref pos);
                if (env == "pmatrix" || env == "bmatrix" || env == "vmatrix" || env == "cases" || env == "matrix")
                {
                    return ParseMatrix(s, ref pos, env, fontSize, ctx, depth + 1);
                }
            }

            if (BigOps.Contains(cmd))
            {
                string sym;
                if (!CmdGlyphs.TryGetValue(cmd, out sym)) sym = cmd;
                bool isWordOp = (cmd == "lim");
                TextBlock tb = new TextBlock
                {
                    Text = sym,
                    FontFamily = MathFont,
                    FontSize = isWordOp ? fontSize * 0.95 : fontSize * 1.42,
                    Foreground = InkBrush,
                    HorizontalAlignment = HorizontalAlignment.Center,
                    VerticalAlignment = VerticalAlignment.Center,
                    Margin = new Thickness(1, -2, 1, -2),
                    Tag = "BIGOP"
                };
                return tb;
            }

            string glyph;
            if (CmdGlyphs.TryGetValue(cmd, out glyph))
            {
                bool isFunc = UprightFuncs.Contains(cmd);
                bool isRel = (cmd == "pm" || cmd == "mp" || cmd == "times" || cmd == "div" || cmd == "cdot" ||
                              cmd == "leq" || cmd == "le" || cmd == "geq" || cmd == "ge" || cmd == "neq" ||
                              cmd == "ne" || cmd == "approx" || cmd == "equiv" || cmd == "sim" || cmd == "propto" ||
                              cmd == "in" || cmd == "notin" || cmd == "subset" || cmd == "subseteq" ||
                              cmd == "supset" || cmd == "supseteq" || cmd == "cup" || cmd == "cap" ||
                              cmd == "to" || cmd == "rightarrow" || cmd == "leftarrow" || cmd == "leftrightarrow" ||
                              cmd == "Rightarrow" || cmd == "Leftarrow" || cmd == "Leftrightarrow");
                bool isLowerGreek = (cmd.Length > 1 && char.IsLower(cmd[0]) && !isFunc && !isRel && cmd != "infty" && cmd != "partial" && cmd != "nabla" && cmd != "emptyset" && cmd != "forall" && cmd != "exists" && cmd != "cdots" && cmd != "dots" && cmd != "ldots" && cmd != "degree");
                return MakeTextRun(glyph, fontSize, isLowerGreek, isRel || isFunc);
            }

            return MakeTextRun("\\" + cmd, fontSize * 0.85, false, false);
        }

        private static string ReadDelimiterToken(string s, ref int pos)
        {
            while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
            if (pos >= s.Length) return "";
            if (s[pos] == '\\')
            {
                pos++;
                if (pos >= s.Length) return "";
                char c = s[pos++];
                if (c == '{' || c == '}' || c == '|') return c.ToString();
                return "";
            }
            char ch = s[pos++];
            if (ch == '.') return "";
            return ch.ToString();
        }

        private static string ReadSimpleBraceText(string s, ref int pos)
        {
            while (pos < s.Length && char.IsWhiteSpace(s[pos])) pos++;
            if (pos >= s.Length || s[pos] != '{') return "";
            int close = FindMatchingBrace(s, pos);
            if (close <= pos) return "";
            string inner = s.Substring(pos + 1, close - pos - 1).Trim();
            pos = close + 1;
            return inner;
        }

        private static int FindMatchingBrace(string s, int openIdx)
        {
            int depth = 0;
            for (int i = openIdx; i < s.Length; i++)
            {
                if (s[i] == '\\' && i + 1 < s.Length) { i++; continue; }
                if (s[i] == '{') depth++;
                else if (s[i] == '}')
                {
                    depth--;
                    if (depth == 0) return i;
                }
            }
            return -1;
        }

        private static UIElement ParseMatrix(string s, ref int pos, string env, double fontSize, RenderContext ctx, int depth)
        {
            string endTag = "\\end{" + env + "}";
            int endIdx = s.IndexOf(endTag, pos, StringComparison.Ordinal);
            string body = endIdx >= 0 ? s.Substring(pos, endIdx - pos) : s.Substring(pos);
            pos = endIdx >= 0 ? endIdx + endTag.Length : s.Length;

            string[] rawRows = Regex.Split(body, @"\\\\");
            List<string[]> gridRows = new List<string[]>();
            int maxCols = 1;
            for (int r = 0; r < rawRows.Length; r++)
            {
                string rt = rawRows[r].Trim();
                if (rt.Length == 0) continue;
                string[] cols = rt.Split('&');
                if (cols.Length > maxCols) maxCols = cols.Length;
                gridRows.Add(cols);
            }
            if (gridRows.Count == 0) return MakeSlotBox(fontSize, false);

            double cellSize = Math.Max(10.0, fontSize * 0.82);
            Grid g = new Grid { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 1, 2, 1) };
            for (int c = 0; c < maxCols; c++) g.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });
            for (int r = 0; r < gridRows.Count; r++) g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

            for (int r = 0; r < gridRows.Count; r++)
            {
                for (int c = 0; c < gridRows[r].Length; c++)
                {
                    int cp = 0;
                    UIElement cell = ParseSequence(gridRows[r][c].Trim(), ref cp, cellSize, '\0', ctx, depth + 1);
                    Border wrap = new Border
                    {
                        Child = cell,
                        Padding = new Thickness(4, 2, 4, 2),
                        HorizontalAlignment = (env == "cases" && c == 0) ? HorizontalAlignment.Left : HorizontalAlignment.Center,
                        VerticalAlignment = VerticalAlignment.Center
                    };
                    Grid.SetRow(wrap, r);
                    Grid.SetColumn(wrap, c);
                    g.Children.Add(wrap);
                }
            }

            string openD = env == "pmatrix" ? "(" : env == "bmatrix" ? "[" : env == "vmatrix" ? "|" : env == "cases" ? "{" : "";
            string closeD = env == "pmatrix" ? ")" : env == "bmatrix" ? "]" : env == "vmatrix" ? "|" : "";
            return BuildDelimited(openD, g, closeD, fontSize);
        }

        private static UIElement BuildFraction(UIElement num, UIElement den, double fontSize)
        {
            Grid g = new Grid { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 2, 0) };
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

            Border numWrap = new Border { Child = num, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(3, 0, 3, 1.5) };
            Border bar = new Border { Height = 1.2, Background = InkBrush, HorizontalAlignment = HorizontalAlignment.Stretch };
            Border denWrap = new Border { Child = den, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(3, 1.5, 3, 0) };

            Grid.SetRow(numWrap, 0);
            Grid.SetRow(bar, 1);
            Grid.SetRow(denWrap, 2);
            g.Children.Add(numWrap);
            g.Children.Add(bar);
            g.Children.Add(denWrap);
            return g;
        }

        private static UIElement BuildRadical(UIElement degree, UIElement radicand, double fontSize)
        {
            StackPanel sp = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(1, 0, 1, 0) };
            if (degree != null)
            {
                Border degWrap = new Border
                {
                    Child = degree,
                    VerticalAlignment = VerticalAlignment.Top,
                    Margin = new Thickness(0, 0, -4, 0)
                };
                sp.Children.Add(degWrap);
            }

            // Crisp radical hook path stretching vertically with radicand
            Path hook = new Path
            {
                Data = Geometry.Parse("M 0,10 L 3,8 L 6,16 L 10,0"),
                Stroke = InkBrush,
                StrokeThickness = 1.3,
                Stretch = Stretch.Fill,
                Width = Math.Max(8, fontSize * 0.48),
                VerticalAlignment = VerticalAlignment.Stretch,
                Margin = new Thickness(0, 0, 0, 1)
            };
            Border radWrap = new Border
            {
                Child = radicand,
                BorderBrush = InkBrush,
                BorderThickness = new Thickness(0, 1.2, 0, 0),
                Padding = new Thickness(2.5, 2, 3, 0),
                VerticalAlignment = VerticalAlignment.Center
            };
            sp.Children.Add(hook);
            sp.Children.Add(radWrap);
            return sp;
        }

        private static UIElement BuildBigOpStack(UIElement op, UIElement sub, UIElement sup)
        {
            Grid g = new Grid { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(2, 0, 3, 0) };
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
            g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

            if (sup != null)
            {
                Border supWrap = new Border { Child = sup, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, 0, 0, -2) };
                Grid.SetRow(supWrap, 0);
                g.Children.Add(supWrap);
            }
            Grid.SetRow(op, 1);
            g.Children.Add(op);
            if (sub != null)
            {
                Border subWrap = new Border { Child = sub, HorizontalAlignment = HorizontalAlignment.Center, Margin = new Thickness(0, -2, 0, 0) };
                Grid.SetRow(subWrap, 2);
                g.Children.Add(subWrap);
            }
            return g;
        }

        private static UIElement BuildScriptGroup(UIElement baseEl, UIElement sub, UIElement sup, double fontSize)
        {
            StackPanel sp = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            sp.Children.Add(baseEl);

            if (sub != null && sup != null)
            {
                Grid g = new Grid { VerticalAlignment = VerticalAlignment.Center, Margin = new Thickness(0.5, 0, 1, 0) };
                g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                g.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
                Border supW = new Border { Child = sup, VerticalAlignment = VerticalAlignment.Top, Margin = new Thickness(0, -fontSize * 0.14, 0, 1) };
                Border subW = new Border { Child = sub, VerticalAlignment = VerticalAlignment.Bottom, Margin = new Thickness(0, 1, 0, -fontSize * 0.12) };
                Grid.SetRow(supW, 0);
                Grid.SetRow(subW, 1);
                g.Children.Add(supW);
                g.Children.Add(subW);
                sp.Children.Add(g);
            }
            else if (sup != null)
            {
                sp.Children.Add(new Border
                {
                    Child = sup,
                    VerticalAlignment = VerticalAlignment.Top,
                    Margin = new Thickness(0.5, -fontSize * 0.16, 1, 0)
                });
            }
            else if (sub != null)
            {
                sp.Children.Add(new Border
                {
                    Child = sub,
                    VerticalAlignment = VerticalAlignment.Bottom,
                    Margin = new Thickness(0.5, 0, 1, -fontSize * 0.16)
                });
            }
            return sp;
        }

        private static UIElement BuildDelimited(string openD, UIElement body, string closeD, double fontSize)
        {
            StackPanel sp = new StackPanel { Orientation = Orientation.Horizontal, VerticalAlignment = VerticalAlignment.Center };
            if (!string.IsNullOrEmpty(openD)) sp.Children.Add(MakeTallDelimiter(openD, fontSize));
            sp.Children.Add(body);
            if (!string.IsNullOrEmpty(closeD)) sp.Children.Add(MakeTallDelimiter(closeD, fontSize));
            return sp;
        }

        private static UIElement MakeTallDelimiter(string delim, double fontSize)
        {
            if (delim == "|")
            {
                return new Border
                {
                    Width = 1.3,
                    Background = InkBrush,
                    VerticalAlignment = VerticalAlignment.Stretch,
                    Margin = new Thickness(2.5, 1, 2.5, 1)
                };
            }
            if (delim == "[")
            {
                return new Border
                {
                    Width = 4.5,
                    BorderBrush = InkBrush,
                    BorderThickness = new Thickness(1.4, 1.4, 0, 1.4),
                    VerticalAlignment = VerticalAlignment.Stretch,
                    Margin = new Thickness(2, 1, 1, 1)
                };
            }
            if (delim == "]")
            {
                return new Border
                {
                    Width = 4.5,
                    BorderBrush = InkBrush,
                    BorderThickness = new Thickness(0, 1.4, 1.4, 1.4),
                    VerticalAlignment = VerticalAlignment.Stretch,
                    Margin = new Thickness(1, 1, 2, 1)
                };
            }
            string pathData = delim == "(" ? "M 6,0 C 0,8 0,24 6,32"
                            : delim == ")" ? "M 0,0 C 6,8 6,24 0,32"
                            : delim == "{" ? "M 6,0 C 2,2 3,12 0,16 C 3,20 2,30 6,32"
                            : delim == "}" ? "M 0,0 C 4,2 3,12 6,16 C 3,20 4,30 0,32"
                            : null;
            if (pathData != null)
            {
                return new Path
                {
                    Data = Geometry.Parse(pathData),
                    Stroke = InkBrush,
                    StrokeThickness = 1.35,
                    Stretch = Stretch.Fill,
                    Width = 6,
                    VerticalAlignment = VerticalAlignment.Stretch,
                    Margin = new Thickness(1.5, 1, 1.5, 1)
                };
            }
            return MakeTextRun(delim, fontSize, false, false);
        }
    }
}
