using System;
using System.Collections;
using System.Collections.Generic;
using System.Net;
using System.Net.Http;
using System.Text;
using System.Text.RegularExpressions;
using System.Web.Script.Serialization;

namespace WordCraft
{
    public static class ChineseTypography
    {
        public static readonly KeyValuePair<string, double>[] ChineseSizes = new KeyValuePair<string, double>[]
        {
            new KeyValuePair<string, double>("初号", 42.0),
            new KeyValuePair<string, double>("小初", 36.0),
            new KeyValuePair<string, double>("一号", 26.0),
            new KeyValuePair<string, double>("小一", 24.0),
            new KeyValuePair<string, double>("二号", 22.0),
            new KeyValuePair<string, double>("小二", 18.0),
            new KeyValuePair<string, double>("三号", 16.0),
            new KeyValuePair<string, double>("小三", 15.0),
            new KeyValuePair<string, double>("四号", 14.0),
            new KeyValuePair<string, double>("小四", 12.0),
            new KeyValuePair<string, double>("五号", 10.5),
            new KeyValuePair<string, double>("小五", 9.0),
            new KeyValuePair<string, double>("六号", 7.5),
            new KeyValuePair<string, double>("小六", 6.5),
            new KeyValuePair<string, double>("七号", 5.5),
            new KeyValuePair<string, double>("八号", 5.0)
        };

        public static string PtToChineseLabel(double pt)
        {
            for (int i = 0; i < ChineseSizes.Length; i++)
            {
                if (Math.Abs(ChineseSizes[i].Value - pt) < 0.25)
                {
                    return ChineseSizes[i].Key;
                }
            }
            return string.Format("{0:0.#}pt", pt);
        }

        public static int CountChineseChars(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            return Regex.Matches(text, @"[\u4e00-\u9fff]").Count;
        }

        public static int CountEnglishWords(string text)
        {
            if (string.IsNullOrEmpty(text)) return 0;
            return Regex.Matches(text, @"\b[A-Za-z0-9]+(?:[-'][A-Za-z0-9]+)*\b").Count;
        }

        public static bool LooksLikeHeading(string line)
        {
            if (string.IsNullOrEmpty(line)) return false;
            string t = line.Trim();
            if (t.Length == 0 || t.Length > 55) return false;
            return DetectHeadingLevel(t) > 0;
        }

        public static int DetectHeadingLevel(string line)
        {
            if (string.IsNullOrEmpty(line)) return 0;
            string t = line.Trim();
            if (t.Length == 0 || t.Length > 60) return 0;
            if (t.EndsWith("。") || t.EndsWith("；") || t.EndsWith("，")) return 0;
            if (Regex.IsMatch(t, @"^第\s*[一二三四五六七八九十百0-9]+\s*[章篇部]")) return 1;
            if (Regex.IsMatch(t, @"^第\s*[一二三四五六七八九十百0-9]+\s*节")) return 2;
            if (Regex.IsMatch(t, @"^[（(]?\s*第\s*\d+\.\d+\.\d+\s*节\s*[）)]?")) return 3;
            if (Regex.IsMatch(t, @"^[（(]?\s*第\s*\d+\.\d+\s*节\s*[）)]?")) return 2;
            if (Regex.IsMatch(t, @"^[一二三四五六七八九十]+[、\.]\s*\S")) return 1;
            if (Regex.IsMatch(t, @"^[（(][一二三四五六七八九十]+[）)]")) return 2;
            if (Regex.IsMatch(t, @"^\d+\.\d+\.\d+(?:[\.\s]+\S|[\u4e00-\u9fffA-Za-z])")) return 3;
            if (Regex.IsMatch(t, @"^\d+\.\d+(?:[\.\s]+\S|[\u4e00-\u9fffA-Za-z])"))
            {
                if (Regex.IsMatch(t, @"^\d+\.\d+\s*(?:%|‰|倍|元|万|亿|秒|分|小时|天|年|月|日|(?:ms|s|kg|g|cm|mm|m|km|pt|px|GB|MB|KB)\b)", RegexOptions.IgnoreCase))
                {
                    return 0;
                }
                return 2;
            }
            if (Regex.IsMatch(t, @"^\d+(?:[\.、]\s*|\s+)\S")) return 1;
            if (t == "摘要" || t == "摘 要" || t == "引言" || t == "结语" || t == "结论" || t == "参考文献" || t == "致谢" || t == "目录") return 1;
            return 0;
        }

        public static string StripHeadingPrefix(string raw)
        {
            if (string.IsNullOrEmpty(raw)) return "";
            string t = raw.Trim();
            t = Regex.Replace(t, @"^[（(]?\s*第\s*[一二三四五六七八九十百0-9]+(?:\.\d+)*\s*[章节篇部]\s*[）)]?[\s、\.]*", "");
            t = Regex.Replace(t, @"^[一二三四五六七八九十]+[、\.]\s*", "");
            t = Regex.Replace(t, @"^[（(][一二三四五六七八九十0-9]+[）)]\s*", "");
            t = Regex.Replace(t, @"^\d+(?:\.\d+)*[\s、\.]*", "");
            return t.Trim();
        }

        public static List<string> ComputeRenumberedHeadings(List<KeyValuePair<int, string>> levelAndRawTexts)
        {
            List<string> result = new List<string>();
            int c1 = 0;
            int c2 = 0;
            int c3 = 0;
            for (int i = 0; i < levelAndRawTexts.Count; i++)
            {
                int lvl = levelAndRawTexts[i].Key;
                string core = StripHeadingPrefix(levelAndRawTexts[i].Value);
                if (core == "摘要" || core == "摘 要" || core == "参考文献" || core == "致谢" || core == "目录")
                {
                    result.Add(core);
                    continue;
                }
                if (lvl == 1)
                {
                    c1++;
                    c2 = 0;
                    c3 = 0;
                    result.Add(c1 + " " + core);
                }
                else if (lvl == 2)
                {
                    if (c1 == 0) c1 = 1;
                    c2++;
                    c3 = 0;
                    result.Add(c1 + "." + c2 + " " + core);
                }
                else if (lvl >= 3)
                {
                    if (c1 == 0) c1 = 1;
                    if (c2 == 0) c2 = 1;
                    c3++;
                    result.Add(c1 + "." + c2 + "." + c3 + " " + core);
                }
                else
                {
                    result.Add(core);
                }
            }
            return result;
        }

        public static string MergePdfLineBreaks(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            string normalized = input.Replace("\r\n", "\r").Replace("\n", "\r").Replace("\v", "\r");
            string[] rawLines = normalized.Split('\r');
            StringBuilder sb = new StringBuilder();
            string pending = "";

            for (int i = 0; i < rawLines.Length; i++)
            {
                string line = rawLines[i].Trim();
                if (line.Length == 0)
                {
                    if (pending.Length > 0)
                    {
                        if (sb.Length > 0) sb.Append('\r');
                        sb.Append(pending);
                        pending = "";
                    }
                    continue;
                }

                if (LooksLikeHeading(line))
                {
                    if (pending.Length > 0)
                    {
                        if (sb.Length > 0) sb.Append('\r');
                        sb.Append(pending);
                        pending = "";
                    }
                    if (sb.Length > 0) sb.Append('\r');
                    sb.Append(line);
                    continue;
                }

                if (pending.Length == 0)
                {
                    pending = line;
                }
                else
                {
                    char last = pending[pending.Length - 1];
                    char first = line[0];
                    bool endsParagraph = last == '。' || last == '！' || last == '？' || last == '：' || last == ':' || last == '；' || last == ';';
                    bool isListItem = Regex.IsMatch(line, @"^(\[\d+\]|\d+[\.、\)）]|[•·\-]\s)");
                    if (endsParagraph || isListItem)
                    {
                        if (sb.Length > 0) sb.Append('\r');
                        sb.Append(pending);
                        pending = line;
                    }
                    else
                    {
                        if (last == '-' && first < 128 && char.IsLetter(first))
                        {
                            pending = pending.Substring(0, pending.Length - 1) + line;
                        }
                        else if (last < 128 && char.IsLetterOrDigit(last) && first < 128 && char.IsLetterOrDigit(first))
                        {
                            pending = pending + " " + line;
                        }
                        else
                        {
                            pending = pending + line;
                        }
                    }
                }
            }

            if (pending.Length > 0)
            {
                if (sb.Length > 0) sb.Append('\r');
                sb.Append(pending);
            }
            return sb.ToString();
        }

        public static string CleanSpacesAndBlankLines(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            string normalized = input.Replace("\r\n", "\r").Replace("\n", "\r").Replace("\v", "\r");
            string[] lines = normalized.Split('\r');
            List<string> cleaned = new List<string>();
            for (int i = 0; i < lines.Length; i++)
            {
                string line = lines[i];
                // Strip leading spaces, fullwidth spaces, tabs
                line = Regex.Replace(line, @"^[ \t\u3000\u00A0]+", "");
                // Strip trailing spaces
                line = Regex.Replace(line, @"[ \t\u3000\u00A0]+$", "");
                // Collapse repeated internal spaces
                line = Regex.Replace(line, @"[ \u00A0]{2,}", " ");
                if (line.Length > 0)
                {
                    cleaned.Add(line);
                }
            }
            return string.Join("\r", cleaned.ToArray());
        }

        public static string NormalizeChinesePunctuation(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            // Protect URLs, emails, and thousands-separator numbers (e.g. 4,000) with placeholders
            List<string> protectedTokens = new List<string>();
            string text = Regex.Replace(input, @"https?://[^\s\u4e00-\u9fff()（）""“”]+|www\.[^\s\u4e00-\u9fff()（）""“”]+|[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}|(?<!\d)\d{1,3}(?:,\d{3})+(?!\d)",
                delegate(Match m)
                {
                    int idx = protectedTokens.Count;
                    protectedTokens.Add(m.Value);
                    return "\uE000" + idx + "\uE001";
                });

            bool hasChinese = CountChineseChars(text) > 0;
            if (hasChinese)
            {
                // Replace commas/semicolons/colons/question/exclamation adjacent to CJK or non-numeric contexts
                text = Regex.Replace(text, @"(?<=[\u4e00-\u9fff\u3000-\u303f\uff00-\uffefA-Za-z0-9）])[,]", "，");
                text = Regex.Replace(text, @"[,](?=[\u4e00-\u9fff])", "，");
                text = Regex.Replace(text, @"(?<=[\u4e00-\u9fff])[;]", "；");
                text = Regex.Replace(text, @"[;](?=[\u4e00-\u9fff])", "；");
                text = Regex.Replace(text, @"(?<=[\u4e00-\u9fff])[:]", "：");
                text = Regex.Replace(text, @"[:](?=[\u4e00-\u9fff])", "：");
                text = Regex.Replace(text, @"(?<=[\u4e00-\u9fff])[?]", "？");
                text = Regex.Replace(text, @"(?<=[\u4e00-\u9fff])[!]", "！");
                // Parentheses adjacent to Chinese characters
                text = Regex.Replace(text, @"\((?=[^()]*[\u4e00-\u9fff])", "（");
                text = Regex.Replace(text, @"(?<=[\u4e00-\u9fff\u3000-\u303fA-Za-z0-9][^()]*)\)", "）");
                // Fix period after Chinese (never touch decimals like 3.14 or abbreviations like e.g.)
                text = Regex.Replace(text, @"(?<=[\u4e00-\u9fff）”）])\.+(?=$|\s|[\r\n\u4e00-\u9fff])", "。");
                // Paired straight double quotes -> Chinese curly quotes
                StringBuilder qsb = new StringBuilder(text.Length);
                bool openQuote = true;
                for (int i = 0; i < text.Length; i++)
                {
                    char c = text[i];
                    if (c == '"')
                    {
                        qsb.Append(openQuote ? '“' : '”');
                        openQuote = !openQuote;
                    }
                    else
                    {
                        qsb.Append(c);
                    }
                }
                text = qsb.ToString();
            }

            // Restore protected tokens
            text = Regex.Replace(text, @"\uE000(\d+)\uE001",
                delegate(Match m)
                {
                    int idx = int.Parse(m.Groups[1].Value);
                    return idx >= 0 && idx < protectedTokens.Count ? protectedTokens[idx] : m.Value;
                });

            return text;
        }

        public static string NormalizeEnglishPunctuation(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            return input
                .Replace("，", ", ")
                .Replace("。", ". ")
                .Replace("；", "; ")
                .Replace("：", ": ")
                .Replace("？", "? ")
                .Replace("！", "! ")
                .Replace("（", "(")
                .Replace("）", ")")
                .Replace("“", "\"")
                .Replace("”", "\"")
                .Replace("‘", "'")
                .Replace("’", "'");
        }

        public static string AddPanguSpacing(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            string text = input;
            text = Regex.Replace(text, @"([\u4e00-\u9fff])([A-Za-z0-9])", "$1 $2");
            text = Regex.Replace(text, @"([A-Za-z0-9])([\u4e00-\u9fff])", "$1 $2");
            return text;
        }

        public static string RemovePanguSpacing(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            string text = input;
            text = Regex.Replace(text, @"([\u4e00-\u9fff])[ ]+([A-Za-z0-9])", "$1$2");
            text = Regex.Replace(text, @"([A-Za-z0-9])[ ]+([\u4e00-\u9fff])", "$1$2");
            return text;
        }

        public static string FullWidthToHalfWidth(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            char[] chars = input.ToCharArray();
            for (int i = 0; i < chars.Length; i++)
            {
                char c = chars[i];
                // Convert only fullwidth digits & ASCII letters (leave CJK punctuation untouched)
                if ((c >= '\uFF10' && c <= '\uFF19') || (c >= '\uFF21' && c <= '\uFF3A') || (c >= '\uFF41' && c <= '\uFF5A'))
                {
                    chars[i] = (char)(c - 0xFEE0);
                }
            }
            return new string(chars);
        }

        public static string ToTitleCase(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            return Regex.Replace(input.ToLowerInvariant(), @"\b[a-z]",
                delegate(Match m) { return m.Value.ToUpperInvariant(); });
        }

        public static string ToUpperCase(string input)
        {
            if (string.IsNullOrEmpty(input)) return "";
            return input.ToUpperInvariant();
        }

        public static List<ReferenceItem> ParseBibTeX(string raw)
        {
            List<ReferenceItem> list = new List<ReferenceItem>();
            if (string.IsNullOrEmpty(raw)) return list;

            MatchCollection entries = Regex.Matches(raw, @"@([a-zA-Z]+)\s*\{\s*[^,]+,([\s\S]*?)\n\}", RegexOptions.Multiline);
            if (entries.Count == 0)
            {
                entries = Regex.Matches(raw, @"@([a-zA-Z]+)\s*\{\s*[^,]+,([\s\S]*?)\}(?=\s*(?:@|$))");
            }

            foreach (Match m in entries)
            {
                string type = m.Groups[1].Value.ToLowerInvariant();
                string body = m.Groups[2].Value;
                ReferenceItem item = new ReferenceItem();
                item.EntryType = type == "inproceedings" || type == "conference" ? "C"
                    : type == "book" ? "M" : "J";
                item.Authors = ExtractBibField(body, "author").Replace(" and ", ", ");
                item.Title = ExtractBibField(body, "title");
                item.Journal = ExtractBibField(body, "journal");
                if (item.Journal.Length == 0) item.Journal = ExtractBibField(body, "booktitle");
                item.Year = ExtractBibField(body, "year");
                item.Volume = ExtractBibField(body, "volume");
                item.Issue = ExtractBibField(body, "number");
                item.Pages = ExtractBibField(body, "pages").Replace("--", "-");
                item.Doi = ExtractBibField(body, "doi");
                if (item.Title.Length > 0)
                {
                    list.Add(item);
                }
            }
            return list;
        }

        private static string ExtractBibField(string body, string field)
        {
            Match m = Regex.Match(body, field + @"\s*=\s*(?:\{([^}]*)\}|""([^""]*)""|(\d+))", RegexOptions.IgnoreCase);
            if (!m.Success) return "";
            string val = m.Groups[1].Success ? m.Groups[1].Value
                : m.Groups[2].Success ? m.Groups[2].Value
                : m.Groups[3].Value;
            return Regex.Replace(val.Trim(), @"\s+", " ");
        }

        public static List<ReferenceItem> ParsePlainReferenceLines(string raw)
        {
            List<ReferenceItem> list = new List<ReferenceItem>();
            if (string.IsNullOrEmpty(raw)) return list;
            string[] lines = raw.Replace("\r\n", "\n").Split('\n');
            for (int i = 0; i < lines.Length; i++)
            {
                string t = lines[i].Trim();
                if (t.Length < 4) continue;
                t = Regex.Replace(t, @"^\[\d+\]\s*", "");
                ReferenceItem item = new ReferenceItem();
                item.RawText = t;
                item.Title = t;
                list.Add(item);
            }
            return list;
        }

        public static ReferenceItem FetchDoiMetadata(string doiInput)
        {
            if (string.IsNullOrEmpty(doiInput)) throw new ArgumentException("DOI 不能为空");
            string doi = doiInput.Trim();
            doi = Regex.Replace(doi, @"^https?://(?:dx\.)?doi\.org/", "", RegexOptions.IgnoreCase);
            doi = Regex.Replace(doi, @"^doi:\s*", "", RegexOptions.IgnoreCase);
            if (doi.Length < 5) throw new ArgumentException("DOI 格式无效: " + doiInput);

            ServicePointManager.SecurityProtocol = SecurityProtocolType.Tls12;
            using (HttpClient client = new HttpClient())
            {
                client.Timeout = TimeSpan.FromSeconds(10);
                client.DefaultRequestHeaders.TryAddWithoutValidation("User-Agent", "WordCraft/1.0 (mailto:local@wordcraft.app)");
                string url = "https://api.crossref.org/works/" + Uri.EscapeDataString(doi);
                HttpResponseMessage resp = client.GetAsync(url).Result;
                if (!resp.IsSuccessStatusCode)
                {
                    throw new Exception("Crossref 查询失败 (" + (int)resp.StatusCode + ")，请检查 DOI 或网络连接。");
                }
                string json = resp.Content.ReadAsStringAsync().Result;
                JavaScriptSerializer ser = new JavaScriptSerializer();
                Dictionary<string, object> root = ser.Deserialize<Dictionary<string, object>>(json);
                Dictionary<string, object> msg = root["message"] as Dictionary<string, object>;
                if (msg == null) throw new Exception("未找到该 DOI 对应的文献元数据。");

                ReferenceItem item = new ReferenceItem();
                item.Doi = doi;
                item.EntryType = "J";
                item.Title = FirstStringFromArray(msg, "title");
                item.Journal = FirstStringFromArray(msg, "container-title");
                item.Volume = GetDictString(msg, "volume");
                item.Issue = GetDictString(msg, "issue");
                item.Pages = GetDictString(msg, "page");

                // Authors
                if (msg.ContainsKey("author") && msg["author"] is ArrayList)
                {
                    List<string> authors = new List<string>();
                    foreach (object aObj in (ArrayList)msg["author"])
                    {
                        Dictionary<string, object> a = aObj as Dictionary<string, object>;
                        if (a == null) continue;
                        string family = GetDictString(a, "family");
                        string given = GetDictString(a, "given");
                        if (family.Length > 0 && given.Length > 0)
                        {
                            authors.Add(family + " " + given);
                        }
                        else if (family.Length > 0)
                        {
                            authors.Add(family);
                        }
                    }
                    item.Authors = string.Join(", ", authors.ToArray());
                }

                // Year
                if (msg.ContainsKey("published-print") || msg.ContainsKey("issued"))
                {
                    Dictionary<string, object> dateObj = (msg.ContainsKey("published-print") ? msg["published-print"] : msg["issued"]) as Dictionary<string, object>;
                    if (dateObj != null && dateObj.ContainsKey("date-parts") && dateObj["date-parts"] is ArrayList)
                    {
                        ArrayList outer = (ArrayList)dateObj["date-parts"];
                        if (outer.Count > 0 && outer[0] is ArrayList && ((ArrayList)outer[0]).Count > 0)
                        {
                            item.Year = Convert.ToString(((ArrayList)outer[0])[0]);
                        }
                    }
                }
                return item;
            }
        }

        private static string GetDictString(Dictionary<string, object> dict, string key)
        {
            if (dict == null || !dict.ContainsKey(key) || dict[key] == null) return "";
            return Convert.ToString(dict[key]).Trim();
        }

        private static string FirstStringFromArray(Dictionary<string, object> dict, string key)
        {
            if (dict == null || !dict.ContainsKey(key) || !(dict[key] is ArrayList)) return "";
            ArrayList arr = (ArrayList)dict[key];
            if (arr.Count == 0 || arr[0] == null) return "";
            return Convert.ToString(arr[0]).Trim();
        }

        public static string FormatReference(ReferenceItem item, string style)
        {
            if (item == null) return "";
            if (!string.IsNullOrEmpty(item.RawText) && string.IsNullOrEmpty(item.Authors) && string.IsNullOrEmpty(item.Year))
            {
                return item.RawText;
            }

            string authors = string.IsNullOrEmpty(item.Authors) ? "Unknown" : item.Authors;
            string title = string.IsNullOrEmpty(item.Title) ? "Untitled" : item.Title;
            string journal = item.Journal ?? "";
            string year = item.Year ?? "";
            string vol = item.Volume ?? "";
            string issue = item.Issue ?? "";
            string pages = item.Pages ?? "";
            string et = string.IsNullOrEmpty(item.EntryType) ? "J" : item.EntryType;

            if (style == "APA")
            {
                StringBuilder sb = new StringBuilder();
                sb.Append(authors);
                if (year.Length > 0) sb.Append(" (" + year + "). ");
                else sb.Append(". ");
                sb.Append(title).Append(". ");
                if (journal.Length > 0) sb.Append(journal);
                if (vol.Length > 0) sb.Append(", ").Append(vol);
                if (issue.Length > 0) sb.Append("(" + issue + ")");
                if (pages.Length > 0) sb.Append(", ").Append(pages);
                sb.Append(".");
                if (!string.IsNullOrEmpty(item.Doi)) sb.Append(" https://doi.org/").Append(item.Doi);
                return sb.ToString();
            }

            if (style == "IEEE")
            {
                StringBuilder sb = new StringBuilder();
                sb.Append(authors).Append(", \"").Append(title).Append(",\" ");
                if (journal.Length > 0) sb.Append(journal).Append(", ");
                if (vol.Length > 0) sb.Append("vol. ").Append(vol).Append(", ");
                if (issue.Length > 0) sb.Append("no. ").Append(issue).Append(", ");
                if (pages.Length > 0) sb.Append("pp. ").Append(pages).Append(", ");
                if (year.Length > 0) sb.Append(year);
                sb.Append(".");
                return sb.ToString();
            }

            // Default: GB/T 7714-2015
            StringBuilder g = new StringBuilder();
            g.Append(authors).Append(". ").Append(title).Append("[").Append(et).Append("]. ");
            if (journal.Length > 0) g.Append(journal).Append(", ");
            if (year.Length > 0) g.Append(year);
            if (vol.Length > 0) g.Append(", ").Append(vol);
            if (issue.Length > 0) g.Append("(").Append(issue).Append(")");
            if (pages.Length > 0) g.Append(": ").Append(pages);
            g.Append(".");
            if (!string.IsNullOrEmpty(item.Doi)) g.Append(" DOI: ").Append(item.Doi).Append(".");
            return g.ToString();
        }

        private static readonly Dictionary<string, string> LatexSymbols = BuildLatexSymbolMap();

        private static Dictionary<string, string> BuildLatexSymbolMap()
        {
            Dictionary<string, string> m = new Dictionary<string, string>(StringComparer.Ordinal);
            // N-ary & calculus
            m["sum"] = "\u2211";
            m["prod"] = "\u220F";
            m["int"] = "\u222B";
            m["iint"] = "\u222C";
            m["iiint"] = "\u222D";
            m["oint"] = "\u222E";
            m["sqrt"] = "\u221A";
            m["partial"] = "\u2202";
            m["nabla"] = "\u2207";
            m["infty"] = "\u221E";

            // Operators & relations
            m["pm"] = "\u00B1";
            m["mp"] = "\u2213";
            m["times"] = "\u00D7";
            m["div"] = "\u00F7";
            m["cdot"] = "\u22C5";
            m["leq"] = "\u2264";
            m["le"] = "\u2264";
            m["geq"] = "\u2265";
            m["ge"] = "\u2265";
            m["neq"] = "\u2260";
            m["ne"] = "\u2260";
            m["approx"] = "\u2248";
            m["equiv"] = "\u2261";
            m["sim"] = "\u223C";
            m["propto"] = "\u221D";
            m["in"] = "\u2208";
            m["notin"] = "\u2209";
            m["subset"] = "\u2282";
            m["subseteq"] = "\u2286";
            m["supset"] = "\u2283";
            m["supseteq"] = "\u2287";
            m["cup"] = "\u222A";
            m["cap"] = "\u2229";
            m["emptyset"] = "\u2205";
            m["forall"] = "\u2200";
            m["exists"] = "\u2203";
            m["to"] = "\u2192";
            m["rightarrow"] = "\u2192";
            m["leftarrow"] = "\u2190";
            m["leftrightarrow"] = "\u2194";
            m["Rightarrow"] = "\u21D2";
            m["Leftarrow"] = "\u21D0";
            m["Leftrightarrow"] = "\u21D4";
            m["cdots"] = "\u2026";
            m["dots"] = "\u2026";
            m["ldots"] = "\u2026";
            m["degree"] = "\u00B0";

            // Greek lowercase
            m["alpha"] = "\u03B1";
            m["beta"] = "\u03B2";
            m["gamma"] = "\u03B3";
            m["delta"] = "\u03B4";
            m["epsilon"] = "\u03B5";
            m["varepsilon"] = "\u03B5";
            m["zeta"] = "\u03B6";
            m["eta"] = "\u03B7";
            m["theta"] = "\u03B8";
            m["vartheta"] = "\u03D1";
            m["iota"] = "\u03B9";
            m["kappa"] = "\u03BA";
            m["lambda"] = "\u03BB";
            m["mu"] = "\u03BC";
            m["nu"] = "\u03BD";
            m["xi"] = "\u03BE";
            m["omicron"] = "\u03BF";
            m["pi"] = "\u03C0";
            m["rho"] = "\u03C1";
            m["varrho"] = "\u03F1";
            m["sigma"] = "\u03C3";
            m["tau"] = "\u03C4";
            m["upsilon"] = "\u03C5";
            m["phi"] = "\u03C6";
            m["varphi"] = "\u03C6";
            m["chi"] = "\u03C7";
            m["psi"] = "\u03C8";
            m["omega"] = "\u03C9";

            // Greek uppercase
            m["Gamma"] = "\u0393";
            m["Delta"] = "\u0394";
            m["Theta"] = "\u0398";
            m["Lambda"] = "\u039B";
            m["Xi"] = "\u039E";
            m["Pi"] = "\u03A0";
            m["Sigma"] = "\u03A3";
            m["Upsilon"] = "\u03A5";
            m["Phi"] = "\u03A6";
            m["Psi"] = "\u03A8";
            m["Omega"] = "\u03A9";

            // Common functions kept as plain text
            string[] funcs = new string[]
            {
                "sin", "cos", "tan", "cot", "sec", "csc",
                "arcsin", "arccos", "arctan", "sinh", "cosh", "tanh",
                "log", "ln", "exp", "lim", "max", "min", "sup", "inf", "det", "arg", "mod"
            };
            for (int i = 0; i < funcs.Length; i++)
            {
                m[funcs[i]] = funcs[i];
            }
            return m;
        }

        private static string ReadBracedGroup(string s, int startIdx, out int nextIdx)
        {
            nextIdx = startIdx;
            if (string.IsNullOrEmpty(s) || startIdx < 0) return null;
            int i = startIdx;
            while (i < s.Length && char.IsWhiteSpace(s[i])) i++;
            if (i >= s.Length || s[i] != '{') return null;
            int depth = 0;
            int contentStart = i + 1;
            for (; i < s.Length; i++)
            {
                char ch = s[i];
                if (ch == '\\' && i + 1 < s.Length)
                {
                    i++;
                    continue;
                }
                if (ch == '{') depth++;
                else if (ch == '}')
                {
                    depth--;
                    if (depth == 0)
                    {
                        nextIdx = i + 1;
                        return s.Substring(contentStart, i - contentStart);
                    }
                }
            }
            return null;
        }

        private static string ExpandFractions(string s)
        {
            string[] cmds = new string[] { "\\dfrac", "\\tfrac", "\\frac" };
            for (int pass = 0; pass < 16; pass++)
            {
                bool changed = false;
                StringBuilder sb = new StringBuilder(s.Length + 16);
                int i = 0;
                while (i < s.Length)
                {
                    string matchedCmd = null;
                    for (int c = 0; c < cmds.Length; c++)
                    {
                        string cmd = cmds[c];
                        if (i + cmd.Length <= s.Length && string.Compare(s, i, cmd, 0, cmd.Length, StringComparison.Ordinal) == 0)
                        {
                            int afterCmd = i + cmd.Length;
                            if (afterCmd < s.Length && !char.IsLetter(s[afterCmd]))
                            {
                                matchedCmd = cmd;
                                break;
                            }
                        }
                    }
                    if (matchedCmd != null)
                    {
                        int afterNum;
                        string num = ReadBracedGroup(s, i + matchedCmd.Length, out afterNum);
                        int afterDen = afterNum;
                        string den = (num != null) ? ReadBracedGroup(s, afterNum, out afterDen) : null;
                        if (num != null && den != null)
                        {
                            sb.Append("(").Append(num).Append(")/(").Append(den).Append(")");
                            i = afterDen;
                            changed = true;
                            continue;
                        }
                    }
                    sb.Append(s[i]);
                    i++;
                }
                s = sb.ToString();
                if (!changed) break;
            }
            return s;
        }

        private static string ExpandSqrts(string s)
        {
            const string cmd = "\\sqrt";
            for (int pass = 0; pass < 16; pass++)
            {
                bool changed = false;
                StringBuilder sb = new StringBuilder(s.Length + 16);
                int i = 0;
                while (i < s.Length)
                {
                    if (i + cmd.Length <= s.Length && string.Compare(s, i, cmd, 0, cmd.Length, StringComparison.Ordinal) == 0)
                    {
                        int j = i + cmd.Length;
                        if (j < s.Length && !char.IsLetter(s[j]))
                        {
                            int k = j;
                            while (k < s.Length && char.IsWhiteSpace(s[k])) k++;
                            string degree = null;
                            if (k < s.Length && s[k] == '[')
                            {
                                int closeBracket = s.IndexOf(']', k + 1);
                                if (closeBracket > k)
                                {
                                    degree = s.Substring(k + 1, closeBracket - k - 1).Trim();
                                    j = closeBracket + 1;
                                }
                            }
                            int afterRad;
                            string rad = ReadBracedGroup(s, j, out afterRad);
                            if (rad != null)
                            {
                                if (degree != null && degree.Length > 0)
                                    sb.Append("\u221A(").Append(degree).Append("&").Append(rad).Append(")");
                                else
                                    sb.Append("\u221A(").Append(rad).Append(")");
                                i = afterRad;
                                changed = true;
                                continue;
                            }
                        }
                    }
                    sb.Append(s[i]);
                    i++;
                }
                s = sb.ToString();
                if (!changed) break;
            }
            return s;
        }

        private static string StripTextWrappers(string s)
        {
            string[] cmds = new string[] { "\\operatorname", "\\mathrm", "\\mathbf", "\\mathit", "\\text" };
            for (int pass = 0; pass < 12; pass++)
            {
                bool changed = false;
                StringBuilder sb = new StringBuilder(s.Length);
                int i = 0;
                while (i < s.Length)
                {
                    string matchedCmd = null;
                    for (int c = 0; c < cmds.Length; c++)
                    {
                        string cmd = cmds[c];
                        if (i + cmd.Length <= s.Length && string.Compare(s, i, cmd, 0, cmd.Length, StringComparison.Ordinal) == 0)
                        {
                            int afterCmd = i + cmd.Length;
                            if (afterCmd < s.Length && !char.IsLetter(s[afterCmd]))
                            {
                                matchedCmd = cmd;
                                break;
                            }
                        }
                    }
                    if (matchedCmd != null)
                    {
                        int afterGrp;
                        string inner = ReadBracedGroup(s, i + matchedCmd.Length, out afterGrp);
                        if (inner != null)
                        {
                            sb.Append(inner);
                            i = afterGrp;
                            changed = true;
                            continue;
                        }
                    }
                    sb.Append(s[i]);
                    i++;
                }
                s = sb.ToString();
                if (!changed) break;
            }
            return s;
        }

        private static string ConvertBracedScripts(string s)
        {
            for (int pass = 0; pass < 16; pass++)
            {
                bool changed = false;
                StringBuilder sb = new StringBuilder(s.Length + 8);
                int i = 0;
                while (i < s.Length)
                {
                    char ch = s[i];
                    if ((ch == '^' || ch == '_') && i + 1 < s.Length)
                    {
                        int afterGrp;
                        string inner = ReadBracedGroup(s, i + 1, out afterGrp);
                        if (inner != null)
                        {
                            sb.Append(ch).Append("(").Append(inner).Append(")");
                            i = afterGrp;
                            changed = true;
                            continue;
                        }
                    }
                    sb.Append(ch);
                    i++;
                }
                s = sb.ToString();
                if (!changed) break;
            }
            return s;
        }

        private static string ConvertMatrixEnvironments(string s)
        {
            return Regex.Replace(s, @"\\begin\{(pmatrix|bmatrix|vmatrix|cases|matrix)\}([\s\S]*?)\\end\{\1\}", delegate(Match m)
            {
                string env = m.Groups[1].Value;
                string body = m.Groups[2].Value.Replace("\r", " ").Replace("\n", " ");
                string[] rawRows = Regex.Split(body, @"\\\\");
                List<string> rows = new List<string>();
                for (int r = 0; r < rawRows.Length; r++)
                {
                    string rt = rawRows[r].Trim();
                    if (rt.Length == 0) continue;
                    string[] rawCols = rt.Split('&');
                    for (int c = 0; c < rawCols.Length; c++)
                    {
                        rawCols[c] = rawCols[c].Trim();
                    }
                    rows.Add(string.Join("&", rawCols));
                }
                string mat = "\u25A0(" + string.Join("@", rows.ToArray()) + ")";
                if (env == "pmatrix") return "(" + mat + ")";
                if (env == "bmatrix") return "[" + mat + "]";
                if (env == "vmatrix") return "|" + mat + "|";
                if (env == "cases") return "{" + mat;
                return mat;
            });
        }

        public static string LatexToWordMathLinear(string input)
        {
            if (string.IsNullOrWhiteSpace(input)) return "";
            string s = input.Trim();

            // Strip visual editor placeholder boxes before converting to Word linear math
            s = s.Replace("\u25A1", "");

            // 1. Strip outer display/inline math delimiters if present
            if (s.Length >= 4 && s.StartsWith("$$") && s.EndsWith("$$"))
                s = s.Substring(2, s.Length - 4).Trim();
            else if (s.Length >= 4 && s.StartsWith("\\[") && s.EndsWith("\\]"))
                s = s.Substring(2, s.Length - 4).Trim();
            else if (s.Length >= 4 && s.StartsWith("\\(") && s.EndsWith("\\)"))
                s = s.Substring(2, s.Length - 4).Trim();
            else if (s.Length >= 2 && s.StartsWith("$") && s.EndsWith("$"))
                s = s.Substring(1, s.Length - 2).Trim();

            // 2. Convert matrices before normalizing \\ and braces
            s = ConvertMatrixEnvironments(s);

            // 3. Normalize \left / \right delimiters and escaped braces
            s = s.Replace("\\left(", "(").Replace("\\right)", ")")
                 .Replace("\\left[", "[").Replace("\\right]", "]")
                 .Replace("\\left|", "|").Replace("\\right|", "|")
                 .Replace("\\left\\{", "{").Replace("\\right\\}", "}")
                 .Replace("\\left.", "").Replace("\\right.", "")
                 .Replace("\\{", "{").Replace("\\}", "}");

            // 4. Expand \frac, \sqrt, and formatting wrappers
            s = ExpandFractions(s);
            s = ExpandSqrts(s);
            s = StripTextWrappers(s);

            // 5. Spacing commands
            s = s.Replace("\\qquad", " ").Replace("\\quad", " ")
                 .Replace("\\,", " ").Replace("\\;", " ").Replace("\\ ", " ");

            // 6. Convert braced scripts ^{...} and _{...}
            s = ConvertBracedScripts(s);

            // 7. Replace LaTeX command tokens using lookup table
            s = Regex.Replace(s, @"\\([A-Za-z]+)", delegate(Match m)
            {
                string key = m.Groups[1].Value;
                string val;
                if (LatexSymbols.TryGetValue(key, out val))
                {
                    return val;
                }
                return m.Value;
            });

            // 8. Collapse whitespace and trim
            s = Regex.Replace(s, @"\s+", " ").Trim();
            return s;
        }
    }
}
