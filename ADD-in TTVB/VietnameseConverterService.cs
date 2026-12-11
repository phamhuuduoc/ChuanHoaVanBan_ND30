using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using System.Text.RegularExpressions;
using Word = Microsoft.Office.Interop.Word;

namespace ADD_in_TTVB
{
    internal enum LegacyEncodingMode
    {
        AutoDetectByFont,
        Tcvn3,
        VniWindows
    }

    internal enum VietnameseCaseMode
    {
        UpperCase,
        LowerCase,
        SentenceCase,
        TitleCase
    }

    /// <summary>
    /// Chuyển đổi bảng mã TCVN3 / VNI sang Unicode, đổi chữ HOA/thường và đọc số thành chữ tiếng Việt.
    /// </summary>
    internal static class VietnameseConverterService
    {
        private static readonly CultureInfo ViCulture = CultureInfo.GetCultureInfo("vi-VN");

        private static readonly Dictionary<char, char> Tcvn3Map = new Dictionary<char, char>
        {
            // a
            { '\u00B5', 'à' }, { '\u00B8', 'á' }, { '\u00B6', 'ả' }, { '\u00B7', 'ã' }, { '\u00B9', 'ạ' },
            // ă
            { '\u00A8', 'ă' }, { '\u00BB', 'ằ' }, { '\u00BE', 'ắ' }, { '\u00BC', 'ẳ' }, { '\u00BD', 'ẵ' }, { '\u00C6', 'ặ' },
            { '\u00A1', 'Ă' },
            // â
            { '\u00A9', 'â' }, { '\u00C7', 'ầ' }, { '\u00CA', 'ấ' }, { '\u00C8', 'ẩ' }, { '\u00C9', 'ẫ' }, { '\u00CB', 'ậ' },
            { '\u00A2', 'Â' },
            // đ
            { '\u00AE', 'đ' }, { '\u00A7', 'Đ' },
            // e
            { '\u00CC', 'è' }, { '\u00D0', 'é' }, { '\u00CE', 'ẻ' }, { '\u00CF', 'ẽ' }, { '\u00D1', 'ẹ' },
            // ê
            { '\u00AA', 'ê' }, { '\u00D2', 'ề' }, { '\u00D5', 'ế' }, { '\u00D3', 'ể' }, { '\u00D4', 'ễ' }, { '\u00D6', 'ệ' },
            { '\u00A3', 'Ê' },
            // i
            { '\u00D7', 'ì' }, { '\u00DD', 'í' }, { '\u00D8', 'ỉ' }, { '\u00DC', 'ĩ' }, { '\u00DE', 'ị' },
            // o
            { '\u00DF', 'ò' }, { '\u00E3', 'ó' }, { '\u00E1', 'ỏ' }, { '\u00E2', 'õ' }, { '\u00E4', 'ọ' },
            // ô
            { '\u00AB', 'ô' }, { '\u00E5', 'ồ' }, { '\u00E8', 'ố' }, { '\u00E6', 'ổ' }, { '\u00E7', 'ỗ' }, { '\u00E9', 'ộ' },
            { '\u00A4', 'Ô' },
            // ơ
            { '\u00AC', 'ơ' }, { '\u00EA', 'ờ' }, { '\u00ED', 'ớ' }, { '\u00EB', 'ở' }, { '\u00EC', 'ỡ' }, { '\u00EE', 'ợ' },
            { '\u00A5', 'Ơ' },
            // u
            { '\u00EF', 'ù' }, { '\u00F3', 'ú' }, { '\u00F1', 'ủ' }, { '\u00F2', 'ũ' }, { '\u00F4', 'ụ' },
            // ư
            { '\u00AD', 'ư' }, { '\u00F5', 'ừ' }, { '\u00F8', 'ứ' }, { '\u00F6', 'ử' }, { '\u00F7', 'ữ' }, { '\u00F9', 'ự' },
            { '\u00A6', 'Ư' },
            // y
            { '\u00FA', 'ỳ' }, { '\u00FD', 'ý' }, { '\u00FB', 'ỷ' }, { '\u00FC', 'ỹ' }, { '\u00FE', 'ỵ' }
        };

        private static readonly KeyValuePair<string, string>[] VniTwoCharPairs =
        {
            // a + dấu
            new KeyValuePair<string, string>("a\u00F9", "á"), new KeyValuePair<string, string>("A\u00D9", "Á"),
            new KeyValuePair<string, string>("a\u00F8", "à"), new KeyValuePair<string, string>("A\u00D8", "À"),
            new KeyValuePair<string, string>("a\u00FB", "ả"), new KeyValuePair<string, string>("A\u00DB", "Ả"),
            new KeyValuePair<string, string>("a\u00F5", "ã"), new KeyValuePair<string, string>("A\u00D5", "Ã"),
            new KeyValuePair<string, string>("a\u00EF", "ạ"), new KeyValuePair<string, string>("A\u00CF", "Ạ"),
            // â
            new KeyValuePair<string, string>("a\u00E2", "â"), new KeyValuePair<string, string>("A\u00C2", "Â"),
            new KeyValuePair<string, string>("a\u00E1", "ấ"), new KeyValuePair<string, string>("A\u00C1", "Ấ"),
            new KeyValuePair<string, string>("a\u00E0", "ầ"), new KeyValuePair<string, string>("A\u00C0", "Ầ"),
            new KeyValuePair<string, string>("a\u00E5", "ẩ"), new KeyValuePair<string, string>("A\u00C5", "Ẩ"),
            new KeyValuePair<string, string>("a\u00E3", "ẫ"), new KeyValuePair<string, string>("A\u00C3", "Ẫ"),
            new KeyValuePair<string, string>("a\u00E4", "ậ"), new KeyValuePair<string, string>("A\u00C4", "Ậ"),
            // ă
            new KeyValuePair<string, string>("a\u00EA", "ă"), new KeyValuePair<string, string>("A\u00CA", "Ă"),
            new KeyValuePair<string, string>("a\u00E9", "ắ"), new KeyValuePair<string, string>("A\u00C9", "Ắ"),
            new KeyValuePair<string, string>("a\u00E8", "ằ"), new KeyValuePair<string, string>("A\u00C8", "Ằ"),
            new KeyValuePair<string, string>("a\u00FA", "ẳ"), new KeyValuePair<string, string>("A\u00DA", "Ẳ"),
            new KeyValuePair<string, string>("a\u00FC", "ẵ"), new KeyValuePair<string, string>("A\u00DC", "Ẵ"),
            new KeyValuePair<string, string>("a\u00EB", "ặ"), new KeyValuePair<string, string>("A\u00CB", "Ặ"),
            // e + dấu
            new KeyValuePair<string, string>("e\u00F9", "é"), new KeyValuePair<string, string>("E\u00D9", "É"),
            new KeyValuePair<string, string>("e\u00F8", "è"), new KeyValuePair<string, string>("E\u00D8", "È"),
            new KeyValuePair<string, string>("e\u00FB", "ẻ"), new KeyValuePair<string, string>("E\u00DB", "Ẻ"),
            new KeyValuePair<string, string>("e\u00F5", "ẽ"), new KeyValuePair<string, string>("E\u00D5", "Ẽ"),
            new KeyValuePair<string, string>("e\u00EF", "ẹ"), new KeyValuePair<string, string>("E\u00CF", "Ẹ"),
            // ê
            new KeyValuePair<string, string>("e\u00E2", "ê"), new KeyValuePair<string, string>("E\u00C2", "Ê"),
            new KeyValuePair<string, string>("e\u00E1", "ế"), new KeyValuePair<string, string>("E\u00C1", "Ế"),
            new KeyValuePair<string, string>("e\u00E0", "ề"), new KeyValuePair<string, string>("E\u00C0", "Ề"),
            new KeyValuePair<string, string>("e\u00E5", "ể"), new KeyValuePair<string, string>("E\u00C5", "Ể"),
            new KeyValuePair<string, string>("e\u00E3", "ễ"), new KeyValuePair<string, string>("E\u00C3", "Ễ"),
            new KeyValuePair<string, string>("e\u00E4", "ệ"), new KeyValuePair<string, string>("E\u00C4", "Ệ"),
            // o + dấu
            new KeyValuePair<string, string>("o\u00F9", "ó"), new KeyValuePair<string, string>("O\u00D9", "Ó"),
            new KeyValuePair<string, string>("o\u00F8", "ò"), new KeyValuePair<string, string>("O\u00D8", "Ò"),
            new KeyValuePair<string, string>("o\u00FB", "ỏ"), new KeyValuePair<string, string>("O\u00DB", "Ỏ"),
            new KeyValuePair<string, string>("o\u00F5", "õ"), new KeyValuePair<string, string>("O\u00D5", "Õ"),
            new KeyValuePair<string, string>("o\u00EF", "ọ"), new KeyValuePair<string, string>("O\u00CF", "Ọ"),
            // ô
            new KeyValuePair<string, string>("o\u00E2", "ô"), new KeyValuePair<string, string>("O\u00C2", "Ô"),
            new KeyValuePair<string, string>("o\u00E1", "ố"), new KeyValuePair<string, string>("O\u00C1", "Ố"),
            new KeyValuePair<string, string>("o\u00E0", "ồ"), new KeyValuePair<string, string>("O\u00C0", "Ồ"),
            new KeyValuePair<string, string>("o\u00E5", "ổ"), new KeyValuePair<string, string>("O\u00C5", "Ổ"),
            new KeyValuePair<string, string>("o\u00E3", "ỗ"), new KeyValuePair<string, string>("O\u00C3", "Ỗ"),
            new KeyValuePair<string, string>("o\u00E4", "ộ"), new KeyValuePair<string, string>("O\u00C4", "Ộ"),
            // ơ (VNI ô + dấu)
            new KeyValuePair<string, string>("\u00F4\u00F9", "ớ"), new KeyValuePair<string, string>("\u00D4\u00D9", "Ớ"),
            new KeyValuePair<string, string>("\u00F4\u00F8", "ờ"), new KeyValuePair<string, string>("\u00D4\u00D8", "Ờ"),
            new KeyValuePair<string, string>("\u00F4\u00FB", "ở"), new KeyValuePair<string, string>("\u00D4\u00DB", "Ở"),
            new KeyValuePair<string, string>("\u00F4\u00F5", "ỡ"), new KeyValuePair<string, string>("\u00D4\u00D5", "Ỡ"),
            new KeyValuePair<string, string>("\u00F4\u00EF", "ợ"), new KeyValuePair<string, string>("\u00D4\u00CF", "Ợ"),
            // u + dấu
            new KeyValuePair<string, string>("u\u00F9", "ú"), new KeyValuePair<string, string>("U\u00D9", "Ú"),
            new KeyValuePair<string, string>("u\u00F8", "ù"), new KeyValuePair<string, string>("U\u00D8", "Ù"),
            new KeyValuePair<string, string>("u\u00FB", "ủ"), new KeyValuePair<string, string>("U\u00DB", "Ủ"),
            new KeyValuePair<string, string>("u\u00F5", "ũ"), new KeyValuePair<string, string>("U\u00D5", "Ũ"),
            new KeyValuePair<string, string>("u\u00EF", "ụ"), new KeyValuePair<string, string>("U\u00CF", "Ụ"),
            // ư (VNI ö + dấu)
            new KeyValuePair<string, string>("\u00F6\u00F9", "ứ"), new KeyValuePair<string, string>("\u00D6\u00D9", "Ứ"),
            new KeyValuePair<string, string>("\u00F6\u00F8", "ừ"), new KeyValuePair<string, string>("\u00D6\u00D8", "Ừ"),
            new KeyValuePair<string, string>("\u00F6\u00FB", "ử"), new KeyValuePair<string, string>("\u00D6\u00DB", "Ử"),
            new KeyValuePair<string, string>("\u00F6\u00F5", "ữ"), new KeyValuePair<string, string>("\u00D6\u00D5", "Ữ"),
            new KeyValuePair<string, string>("\u00F6\u00EF", "ự"), new KeyValuePair<string, string>("\u00D6\u00CF", "Ự"),
            // y + dấu
            new KeyValuePair<string, string>("y\u00F9", "ý"), new KeyValuePair<string, string>("Y\u00D9", "Ý"),
            new KeyValuePair<string, string>("y\u00F8", "ỳ"), new KeyValuePair<string, string>("Y\u00D8", "Ỳ"),
            new KeyValuePair<string, string>("y\u00FB", "ỷ"), new KeyValuePair<string, string>("Y\u00DB", "Ỷ"),
            new KeyValuePair<string, string>("y\u00F5", "ỹ"), new KeyValuePair<string, string>("Y\u00D5", "Ỹ")
        };

        private static readonly Dictionary<char, char> VniSingleMap = new Dictionary<char, char>
        {
            { '\u00F1', 'đ' }, { '\u00D1', 'Đ' },
            { '\u00F4', 'ơ' }, { '\u00D4', 'Ơ' },
            { '\u00F6', 'ư' }, { '\u00D6', 'Ư' },
            { '\u00EC', 'ì' }, { '\u00CC', 'Ì' },
            { '\u00ED', 'í' }, { '\u00DD', 'Í' },
            { '\u00E6', 'ỉ' }, { '\u00C6', 'Ỉ' },
            { '\u00F3', 'ĩ' }, { '\u00D3', 'Ĩ' },
            { '\u00F2', 'ị' }, { '\u00D2', 'Ị' },
            { '\u00EE', 'ỵ' }, { '\u00CE', 'Ỵ' }
        };

        private static readonly Dictionary<string, string> VniTwoCharMap = BuildVniTwoCharMap();

        private static Dictionary<string, string> BuildVniTwoCharMap()
        {
            Dictionary<string, string> map = new Dictionary<string, string>(VniTwoCharPairs.Length, StringComparer.Ordinal);
            foreach (KeyValuePair<string, string> pair in VniTwoCharPairs)
            {
                map[pair.Key] = pair.Value;
            }
            return map;
        }

        internal static bool IsTcvn3Font(string fontName)
        {
            return !string.IsNullOrEmpty(fontName) &&
                   fontName.StartsWith(".Vn", StringComparison.OrdinalIgnoreCase);
        }

        internal static bool IsVniFont(string fontName)
        {
            return !string.IsNullOrEmpty(fontName) &&
                   fontName.StartsWith("VNI-", StringComparison.OrdinalIgnoreCase);
        }

        internal static bool IsLegacyFont(string fontName)
        {
            return IsTcvn3Font(fontName) || IsVniFont(fontName);
        }

        internal static string ConvertTcvn3ToUnicode(string input, bool allCapsFont = false)
        {
            if (string.IsNullOrEmpty(input))
            {
                return input;
            }

            StringBuilder sb = new StringBuilder(input.Length);
            foreach (char ch in input)
            {
                sb.Append(Tcvn3Map.TryGetValue(ch, out char mapped) ? mapped : ch);
            }

            string result = sb.ToString();
            return allCapsFont ? result.ToUpper(ViCulture) : result;
        }

        internal static string ConvertVniToUnicode(string input)
        {
            if (string.IsNullOrEmpty(input))
            {
                return input;
            }

            // Duyệt một lượt từ trái sang phải để ký tự Unicode đã ghép cặp (ò, ó, ô...) không bị ánh xạ lại qua VniSingleMap.
            StringBuilder sb = new StringBuilder(input.Length);
            int i = 0;
            while (i < input.Length)
            {
                if (i + 1 < input.Length)
                {
                    string pair = input.Substring(i, 2);
                    if (VniTwoCharMap.TryGetValue(pair, out string mappedPair))
                    {
                        sb.Append(mappedPair);
                        i += 2;
                        continue;
                    }
                }

                char ch = input[i];
                sb.Append(VniSingleMap.TryGetValue(ch, out char mappedSingle) ? mappedSingle : ch);
                i++;
            }

            return sb.ToString();
        }

        /// <summary>
        /// Chuyển đổi toàn bộ văn bản (hoặc vùng chọn) từ TCVN3 / VNI sang Unicode Times New Roman, bảo toàn in đậm/nghiêng/bảng.
        /// </summary>
        internal static int ConvertLegacyToUnicodeInDocument(
            Word.Application app,
            Word.Document doc,
            LegacyEncodingMode mode)
        {
            int convertedRuns = 0;
            bool hasSelection = app.Selection.Type != Word.WdSelectionType.wdSelectionIP;
            Word.Range scope = hasSelection ? app.Selection.Range : doc.Content;

            foreach (Word.Paragraph p in scope.Paragraphs)
            {
                Word.Range pRng = p.Range;
                string pFont = pRng.Font.Name;

                if (mode == LegacyEncodingMode.AutoDetectByFont && !string.IsNullOrEmpty(pFont) && !IsLegacyFont(pFont))
                {
                    continue;
                }

                foreach (Word.Range wordRng in pRng.Words)
                {
                    string wText = wordRng.Text;
                    if (string.IsNullOrWhiteSpace(wText) || wText == "\r" || wText == "\a")
                    {
                        continue;
                    }

                    string wFont = wordRng.Font.Name;
                    if (string.IsNullOrEmpty(wFont))
                    {
                        // Đoạn pha trộn nhiều font trong 1 từ: duyệt từng ký tự.
                        foreach (Word.Range chRng in wordRng.Characters)
                        {
                            if (ConvertSingleRange(chRng, mode))
                            {
                                convertedRuns++;
                            }
                        }
                    }
                    else
                    {
                        if (ConvertSingleRange(wordRng, mode))
                        {
                            convertedRuns++;
                        }
                    }
                }
            }

            return convertedRuns;
        }

        private static bool ConvertSingleRange(Word.Range rng, LegacyEncodingMode mode)
        {
            string raw = rng.Text;
            if (string.IsNullOrEmpty(raw) || raw == "\r" || raw == "\a")
            {
                return false;
            }

            string font = rng.Font.Name ?? string.Empty;
            LegacyEncodingMode effectiveMode = mode;
            if (mode == LegacyEncodingMode.AutoDetectByFont)
            {
                if (IsTcvn3Font(font))
                {
                    effectiveMode = LegacyEncodingMode.Tcvn3;
                }
                else if (IsVniFont(font))
                {
                    effectiveMode = LegacyEncodingMode.VniWindows;
                }
                else
                {
                    return false;
                }
            }

            bool allCapsFont = effectiveMode == LegacyEncodingMode.Tcvn3 &&
                               font.EndsWith("H", StringComparison.OrdinalIgnoreCase);

            string converted = effectiveMode == LegacyEncodingMode.Tcvn3
                ? ConvertTcvn3ToUnicode(raw, allCapsFont)
                : ConvertVniToUnicode(raw);

            if (!string.Equals(converted, raw, StringComparison.Ordinal) || IsLegacyFont(font))
            {
                if (!string.Equals(converted, raw, StringComparison.Ordinal))
                {
                    rng.Text = converted;
                }
                rng.Font.Name = "Times New Roman";
                rng.LanguageID = Word.WdLanguageID.wdVietnamese;
                return true;
            }

            return false;
        }

        /// <summary>
        /// Đổi chữ HOA / thường / Hoa đầu câu / Hoa mỗi từ chuẩn tiếng Việt trên vùng đang chọn (giữ định dạng).
        /// </summary>
        internal static int ChangeCaseInSelection(Word.Application app, VietnameseCaseMode caseMode)
        {
            if (app.Selection.Type == Word.WdSelectionType.wdSelectionIP)
            {
                return 0;
            }

            int updated = 0;
            bool startOfSentence = true;

            foreach (Word.Range wordRng in app.Selection.Range.Words)
            {
                string raw = wordRng.Text;
                if (string.IsNullOrEmpty(raw) || raw == "\r" || raw == "\a")
                {
                    startOfSentence = true;
                    continue;
                }

                string transformed = raw;
                switch (caseMode)
                {
                    case VietnameseCaseMode.UpperCase:
                        transformed = raw.ToUpper(ViCulture);
                        break;
                    case VietnameseCaseMode.LowerCase:
                        transformed = raw.ToLower(ViCulture);
                        break;
                    case VietnameseCaseMode.TitleCase:
                        transformed = ToVietnameseTitleCase(raw);
                        break;
                    case VietnameseCaseMode.SentenceCase:
                        transformed = ToVietnameseSentenceCase(raw, ref startOfSentence);
                        break;
                }

                if (!string.Equals(transformed, raw, StringComparison.Ordinal))
                {
                    wordRng.Text = transformed;
                    updated++;
                }
            }

            return updated;
        }

        private static string ToVietnameseTitleCase(string token)
        {
            string lower = token.ToLower(ViCulture);
            char[] chars = lower.ToCharArray();
            for (int i = 0; i < chars.Length; i++)
            {
                if (char.IsLetter(chars[i]))
                {
                    chars[i] = char.ToUpper(chars[i], ViCulture);
                    break;
                }
            }
            return new string(chars);
        }

        private static string ToVietnameseSentenceCase(string token, ref bool startOfSentence)
        {
            string lower = token.ToLower(ViCulture);
            if (startOfSentence)
            {
                char[] chars = lower.ToCharArray();
                for (int i = 0; i < chars.Length; i++)
                {
                    if (char.IsLetter(chars[i]))
                    {
                        chars[i] = char.ToUpper(chars[i], ViCulture);
                        startOfSentence = false;
                        break;
                    }
                }
                lower = new string(chars);
            }

            string trimmed = token.TrimEnd();
            if (trimmed.EndsWith(".") || trimmed.EndsWith("?") || trimmed.EndsWith("!") || trimmed.EndsWith("\r"))
            {
                startOfSentence = true;
            }

            return lower;
        }

        /// <summary>
        /// Đọc số thành chữ tiếng Việt (hỗ trợ cả phần thập phân và tùy chọn thêm "đồng").
        /// </summary>
        internal static string NumberToVietnameseWords(string numberInput, bool appendCurrencyDong)
        {
            if (string.IsNullOrWhiteSpace(numberInput))
            {
                return string.Empty;
            }

            string cleaned = Regex.Replace(numberInput.Trim(), @"[\s\.]", string.Empty);
            bool isNegative = cleaned.StartsWith("-", StringComparison.Ordinal);
            if (isNegative)
            {
                cleaned = cleaned.Substring(1);
            }

            string[] parts = cleaned.Split(',');
            string intPart = Regex.Replace(parts[0], @"[^\d]", string.Empty);
            if (string.IsNullOrEmpty(intPart))
            {
                return string.Empty;
            }

            intPart = intPart.TrimStart('0');
            if (string.IsNullOrEmpty(intPart))
            {
                intPart = "0";
            }

            string words = ReadIntegerString(intPart);
            if (parts.Length > 1)
            {
                string frac = Regex.Replace(parts[1], @"[^\d]", string.Empty);
                if (!string.IsNullOrEmpty(frac))
                {
                    words += " phẩy " + ReadFractionDigits(frac);
                }
            }

            if (isNegative)
            {
                words = "âm " + words;
            }

            if (appendCurrencyDong)
            {
                words += " đồng";
            }

            if (words.Length > 0)
            {
                words = char.ToUpper(words[0], ViCulture) + words.Substring(1);
            }
            return words;
        }

        private static string ReadIntegerString(string digits)
        {
            if (digits == "0")
            {
                return "không";
            }

            string[] unitNames = { "", "nghìn", "triệu", "tỷ", "nghìn tỷ", "triệu tỷ" };
            List<string> groups = new List<string>();

            for (int i = digits.Length; i > 0; i -= 3)
            {
                int start = Math.Max(0, i - 3);
                groups.Add(digits.Substring(start, i - start));
            }

            List<string> resultParts = new List<string>();
            for (int idx = groups.Count - 1; idx >= 0; idx--)
            {
                int groupVal = int.Parse(groups[idx], CultureInfo.InvariantCulture);
                if (groupVal == 0)
                {
                    continue;
                }

                bool hasHigherGroup = idx < groups.Count - 1;
                string groupWords = ReadThreeDigits(groupVal, hasHigherGroup);
                string unit = idx < unitNames.Length ? unitNames[idx] : string.Empty;
                resultParts.Add(string.IsNullOrEmpty(unit) ? groupWords : $"{groupWords} {unit}");
            }

            return string.Join(" ", resultParts).Trim();
        }

        private static string ReadThreeDigits(int number, bool readZeroHundreds)
        {
            string[] digitNames = { "không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín" };

            int hundreds = number / 100;
            int tens = (number % 100) / 10;
            int ones = number % 10;

            List<string> parts = new List<string>();
            if (hundreds > 0 || readZeroHundreds)
            {
                parts.Add($"{digitNames[hundreds]} trăm");
                if (tens == 0 && ones > 0)
                {
                    parts.Add("linh");
                }
            }

            if (tens > 1)
            {
                parts.Add($"{digitNames[tens]} mươi");
                if (ones == 1)
                {
                    parts.Add("mốt");
                }
                else if (ones == 4)
                {
                    parts.Add("tư");
                }
                else if (ones == 5)
                {
                    parts.Add("lăm");
                }
                else if (ones > 0)
                {
                    parts.Add(digitNames[ones]);
                }
            }
            else if (tens == 1)
            {
                parts.Add("mười");
                if (ones == 5)
                {
                    parts.Add("lăm");
                }
                else if (ones > 0)
                {
                    parts.Add(digitNames[ones]);
                }
            }
            else if (ones > 0)
            {
                parts.Add(digitNames[ones]);
            }

            return string.Join(" ", parts);
        }

        private static string ReadFractionDigits(string frac)
        {
            string[] digitNames = { "không", "một", "hai", "ba", "bốn", "năm", "sáu", "bảy", "tám", "chín" };
            List<string> parts = new List<string>(frac.Length);
            foreach (char c in frac)
            {
                parts.Add(digitNames[c - '0']);
            }
            return string.Join(" ", parts);
        }
    }
}

