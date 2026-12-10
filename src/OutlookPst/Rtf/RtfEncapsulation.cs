using System;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using System.Text;
using OutlookPst.Foundation;

namespace OutlookPst.Rtf;

/// <summary>What an RTF body was made from (MS-OXRTFEX 2.2.3.1).</summary>
internal enum EncapsulatedFormat
{
    /// <summary>The RTF is a document of its own: nothing is encapsulated in it.</summary>
    None,

    /// <summary>The RTF was made from HTML and holds it (<c>\fromhtml1</c>).</summary>
    Html,

    /// <summary>The RTF was made from plain text (<c>\fromtext</c>).</summary>
    PlainText,
}

/// <summary>
/// Takes the HTML or the plain text out of RTF that encapsulates it (MS-OXRTFEX). Outlook and Exchange keep the body
/// of many HTML mails only as compressed RTF that holds the HTML, with the parts that are not in the HTML marked to be
/// left out.
/// </summary>
internal static class RtfEncapsulation
{
    /// <summary>How many tokens at the start may name the encapsulation (MS-OXRTFEX 2.2.3.1).</summary>
    private const int HeaderTokens = 10;

    /// <summary>The destinations whose groups give no text (from the RTF specification), apart from the font table.</summary>
    private static readonly HashSet<string> HiddenDestinations = new HashSet<string>(StringComparer.Ordinal)
    {
        "aftncn", "aftnsep", "aftnsepc", "annotation", "atnauthor", "atndate", "atnicn", "atnid", "atnparent",
        "atnref", "atntime", "atrfend", "atrfstart", "author", "background", "bkmkend", "bkmkstart", "blipuid",
        "buptim", "category", "colorschememapping", "colortbl", "comment", "company", "creatim", "datafield",
        "datastore", "defchp", "defpap", "do", "doccomm", "docvar", "dptxbxtext", "ebcend", "ebcstart",
        "factoidname", "falt", "fchars", "ffdeftext", "ffentrymcr", "ffexitmcr", "ffformat", "ffhelptext", "ffl",
        "ffname", "ffstattext", "file", "filetbl", "fldinst", "fldtype", "fname", "fontemb", "fontfile", "footer",
        "footerf", "footerl", "footerr", "footnote", "formfield", "ftncn", "ftnsep", "ftnsepc", "g", "generator",
        "gridtbl", "header", "headerf", "headerl", "headerr", "hl", "hlfr", "hlinkbase", "hlloc", "hlsrc", "hsv",
        "info", "keycode", "keywords", "latentstyles", "lchars", "levelnumbers", "leveltext", "lfolevel", "linkval",
        "list", "listlevel", "listname", "listoverride", "listoverridetable", "listpicture", "liststylename",
        "listtable", "listtext", "lsdlockedexcept", "macc", "maccPr", "mailmerge", "manager", "mhtmltag", "mmath",
        "mmathPr", "nesttableprops", "nextfile", "nonesttables", "objalias", "objclass", "objdata", "object",
        "objname", "objsect", "objtime", "oldcprops", "oldpprops", "oldsprops", "oldtprops", "oleclsid",
        "operator", "panose", "password", "passwordhash", "pgp", "pgptbl", "picprop", "pict", "pn", "pnseclvl",
        "pntext", "pntxta", "pntxtb", "printim", "private", "propname", "protend", "protstart", "protusertbl",
        "pxe", "result", "revtbl", "revtim", "rsidtbl", "rxe", "shp", "shpgrp", "shpinst", "shppict", "shprslt",
        "shptxt", "sn", "sp", "staticval", "stylesheet", "subject", "sv", "svb", "tc", "template", "themedata",
        "title", "txe", "ud", "upr", "userprops", "wgrffmtfilter", "windowcaption", "writereservation",
        "writereservhash", "xe", "xform", "xmlattrname", "xmlattrvalue", "xmlclose", "xmlname", "xmlnstbl",
        "xmlopen",
    };

    /// <summary>
    /// What the RTF was made from, as its first ten tokens tell (MS-OXRTFEX 2.2.3.1): <c>\fromhtml1</c> for HTML,
    /// <c>\fromtext</c> for plain text.
    /// </summary>
    public static EncapsulatedFormat Detect(ReadOnlySpan<byte> rtf) => ReadHeader(rtf).Format;

    /// <summary>Takes the HTML out of RTF made from HTML (MS-OXRTFEX 2.2.3.2).</summary>
    /// <returns>False when the RTF does not encapsulate HTML.</returns>
    public static bool TryExtractHtml(ReadOnlySpan<byte> rtf, [NotNullWhen(true)] out string? html)
    {
        var header = ReadHeader(rtf);
        html = header.Format == EncapsulatedFormat.Html ? new Parser(rtf, header.CodePage, html: true).Run() : null;
        return html != null;
    }

    /// <summary>Takes the plain text out of RTF made from plain text (MS-OXRTFEX 2.2.3.3).</summary>
    /// <returns>False when the RTF was not made from plain text.</returns>
    public static bool TryExtractText(ReadOnlySpan<byte> rtf, [NotNullWhen(true)] out string? text)
    {
        var header = ReadHeader(rtf);
        text = header.Format == EncapsulatedFormat.PlainText ? new Parser(rtf, header.CodePage, html: false).Run() : null;
        return text != null;
    }

    /// <summary>
    /// The RTF as text. RTF is 7-bit ASCII with escapes, but writers may put other bytes in it: those are in the code
    /// page the header names (<c>\ansicpg</c>), which is used to decode them.
    /// </summary>
    public static string GetString(ReadOnlySpan<byte> rtf) =>
        (CodePages.Find(ReadHeader(rtf).CodePage) ?? PstReadOptions.Windows1252).GetString(rtf);

    /// <summary>
    /// The encapsulation and the default code page that the start of the RTF names. The encapsulation counts only in
    /// the first ten tokens, which must be group starts and control words; the code page is read up to the first
    /// group inside the document or the first text.
    /// </summary>
    private static (EncapsulatedFormat Format, int CodePage) ReadHeader(ReadOnlySpan<byte> rtf)
    {
        var format = EncapsulatedFormat.None;
        int codePage = 1252;
        bool inHeader = true;
        int position = 0;
        int tokens = 0;
        int depth = 0;
        if (!rtf.StartsWith("{\\rtf"u8)) return (format, codePage);
        while (position < rtf.Length && tokens < 64)
        {
            byte c = rtf[position];
            if (c is (byte)'\r' or (byte)'\n')
            {
                position++;
                continue;
            }
            tokens++;
            if (c == '{')
            {
                position++;
                if (++depth > 1) break; // the font table or another group: the header is over
                continue;
            }
            if (c != '\\' || !ReadControlWord(rtf, ref position, out var word, out bool hasParameter, out int parameter))
            {
                inHeader = false;
                break;
            }
            if (tokens <= HeaderTokens && inHeader && format == EncapsulatedFormat.None)
            {
                if (word == "fromhtml" && hasParameter && parameter == 1) format = EncapsulatedFormat.Html;
                else if (word == "fromtext") format = EncapsulatedFormat.PlainText;
            }
            codePage = word switch
            {
                "ansicpg" when hasParameter && parameter > 0 => parameter,
                "mac" => 10000,
                "pc" => 437,
                "pca" => 850,
                _ => codePage,
            };
        }
        return (format, codePage);
    }

    /// <summary>
    /// Reads the control word at <paramref name="position"/>, a backslash followed by letters, an optional number and
    /// an optional space. False, with the position unchanged, for anything else.
    /// </summary>
    private static bool ReadControlWord(ReadOnlySpan<byte> rtf, ref int position, out string word, out bool hasParameter, out int parameter)
    {
        word = string.Empty;
        hasParameter = false;
        parameter = 0;
        int start = position + 1;
        int end = start;
        while (end < rtf.Length && end - start < 32 && IsLetter(rtf[end])) end++;
        if (end == start) return false;
        word = Encoding.ASCII.GetString(rtf[start..end]);

        bool negative = end < rtf.Length && rtf[end] == '-' && end + 1 < rtf.Length && IsDigit(rtf[end + 1]);
        if (negative) end++;
        long value = 0;
        int digits = 0;
        while (end < rtf.Length && IsDigit(rtf[end]))
        {
            // The specification allows ten digits and a 16-bit or 32-bit value; more digits are read but not kept.
            if (digits++ < 10) value = value * 10 + (rtf[end] - '0');
            end++;
        }
        if (digits > 0)
        {
            hasParameter = true;
            value = Math.Min(value, int.MaxValue);
            parameter = (int)(negative ? -value : value);
        }
        if (end < rtf.Length && rtf[end] == ' ') end++; // the space ends the word and is not text
        position = end;
        return true;
    }

    private static bool IsLetter(byte c) => (uint)((c | 0x20) - 'a') <= 'z' - 'a';

    private static bool IsDigit(byte c) => (uint)(c - '0') <= 9;

    private static int HexValue(byte c) => c switch
    {
        >= (byte)'0' and <= (byte)'9' => c - '0',
        >= (byte)'a' and <= (byte)'f' => c - 'a' + 10,
        >= (byte)'A' and <= (byte)'F' => c - 'A' + 10,
        _ => -1,
    };

    /// <summary>The Windows code page of an RTF character set (<c>\fcharset</c>), or 0 for none that fits.</summary>
    private static int CodePageOfCharset(int charset) => charset switch
    {
        0 => 1252,
        77 => 10000,
        78 => 10001,
        79 => 10003,
        80 => 10008,
        81 => 10002,
        83 => 10005,
        84 => 10004,
        85 => 10006,
        86 => 10081,
        87 => 10021,
        88 => 10029,
        89 => 10007,
        128 => 932,
        129 => 949,
        130 => 1361,
        134 => 936,
        136 => 950,
        161 => 1253,
        162 => 1254,
        163 => 1258,
        177 => 1255,
        178 or 179 or 180 or 181 => 1256,
        186 => 1257,
        204 => 1251,
        222 => 874,
        238 => 1250,
        254 => 437,
        255 => 850,
        _ => 0, // 1 (default), 2 (symbol) and unknown sets: the document's code page
    };

    /// <summary>How deep groups are remembered. Outlook and Word write a dozen levels; no reader takes thousands.</summary>
    private const int MaxGroupDepth = 1024;

    /// <summary>The state RTF keeps per group: entering a group copies it, leaving the group restores it.</summary>
    private struct GroupState
    {
        /// <summary>In a destination that gives no text.</summary>
        public bool Hidden;

        /// <summary>In an HTMLTAG destination: HTML that is copied as it is.</summary>
        public bool InHtmlTag;

        /// <summary>After <c>\htmlrtf</c>: RTF that was not in the HTML.</summary>
        public bool Suppressed;

        /// <summary>In the font table.</summary>
        public bool InFontTable;

        /// <summary>The current font.</summary>
        public int Font;

        /// <summary>How many characters stand in for a character given as <c>\u</c> (<c>\uc</c>).</summary>
        public int UnicodeSkip;

        /// <summary>The next control word, after <c>\*</c>, starts a destination that may be ignored.</summary>
        public bool IgnorableDestination;
    }

    /// <summary>One pass over the RTF that writes the HTML or the text it encapsulates.</summary>
    private ref struct Parser
    {
        private readonly ReadOnlySpan<byte> _rtf;
        private readonly bool _html;
        private readonly int _documentCodePage;
        private readonly StringBuilder _output;
        private readonly List<byte> _pending;
        private readonly Dictionary<int, int> _fontCodePages;
        private readonly Stack<GroupState> _groups;
        private int _groupsBeyond;
        private GroupState _state;
        private int _pendingCodePage;
        private int _defaultFont;
        private int _definedFont;
        private int _skipCharacters;

        public Parser(ReadOnlySpan<byte> rtf, int documentCodePage, bool html)
        {
            _rtf = rtf;
            _html = html;
            _documentCodePage = documentCodePage;
            _output = new StringBuilder(rtf.Length / 2);
            _pending = new List<byte>();
            _fontCodePages = new Dictionary<int, int>();
            _groups = new Stack<GroupState>();
            _state = new GroupState { Font = -1, UnicodeSkip = 1 };
            _pendingCodePage = documentCodePage;
            _defaultFont = -1;
            _definedFont = -1;
            _skipCharacters = 0;
        }

        public string Run()
        {
            int position = 0;
            while (position < _rtf.Length)
            {
                byte c = _rtf[position];
                switch (c)
                {
                    case (byte)'{':
                        position++;
                        // Groups below MaxGroupDepth are counted, not remembered: they keep the state of the
                        // deepest group remembered, and text made of nothing but braces takes no memory for them.
                        if (_groups.Count < MaxGroupDepth) _groups.Push(_state);
                        else _groupsBeyond++;
                        _state.IgnorableDestination = false;
                        _skipCharacters = 0;
                        break;
                    case (byte)'}':
                        position++;
                        if (_groupsBeyond > 0) _groupsBeyond--;
                        else if (_groups.Count > 0) _state = _groups.Pop();
                        _skipCharacters = 0;
                        break;
                    case (byte)'\\':
                        ReadControl(ref position);
                        break;
                    case (byte)'\r' or (byte)'\n' or 0:
                        position++; // line ends in RTF are not text
                        break;
                    default:
                        position++;
                        Text(c);
                        break;
                }
            }
            Flush();
            return _output.ToString();
        }

        private void ReadControl(ref int position)
        {
            if (ReadControlWord(_rtf, ref position, out var word, out bool hasParameter, out int parameter))
            {
                Word(word, hasParameter, parameter, ref position);
                return;
            }

            // A control symbol: a backslash and one character.
            if (position + 1 >= _rtf.Length)
            {
                position = _rtf.Length;
                return;
            }
            byte symbol = _rtf[position + 1];
            position += 2;
            switch (symbol)
            {
                case (byte)'\'':
                    int high = position < _rtf.Length ? HexValue(_rtf[position]) : -1;
                    int low = position + 1 < _rtf.Length ? HexValue(_rtf[position + 1]) : -1;
                    if (high < 0 || low < 0) return; // a broken escape gives nothing
                    position += 2;
                    Text((byte)(high << 4 | low));
                    break;
                case (byte)'*':
                    _state.IgnorableDestination = true;
                    break;
                case (byte)'{' or (byte)'}' or (byte)'\\':
                    Text(symbol);
                    break;
                case (byte)'~':
                    Character('\u00A0');
                    break;
                case (byte)'_':
                    Character('\u00AD'); // MS-OXRTFEX 2.1.3.1.4.2 gives the soft hyphen
                    break;
                case (byte)'\r' or (byte)'\n':
                    Character("\r\n"); // the same as \par
                    break;
                default:
                    Character(null); // \- and other symbols have no text, but stand in for a character after \u
                    break;
            }
        }

        private void Word(string word, bool hasParameter, int parameter, ref int position)
        {
            if (word == "bin")
            {
                // Binary data: skipped as a whole, whatever it holds.
                position = (int)Math.Min(_rtf.Length, (long)position + Math.Max(parameter, 0));
                return;
            }

            if (_state.IgnorableDestination)
            {
                _state.IgnorableDestination = false;
                if (_html && word == "htmltag" && !_state.Hidden)
                {
                    _state.InHtmlTag = true;
                    _state.Suppressed = false;
                }
                else
                {
                    _state.Hidden = true;
                }
                return;
            }
            if (word == "fonttbl")
            {
                _state.InFontTable = true;
                return;
            }
            if (HiddenDestinations.Contains(word))
            {
                _state.Hidden = true;
                return;
            }
            if (_state.Hidden) return;

            if (_state.InFontTable)
            {
                switch (word)
                {
                    case "f" when hasParameter:
                        _definedFont = parameter;
                        break;
                    case "fcharset" when hasParameter && _definedFont >= 0 && !_fontCodePages.ContainsKey(_definedFont):
                        _fontCodePages[_definedFont] = CodePageOfCharset(parameter);
                        break;
                    case "cpg" when hasParameter && _definedFont >= 0:
                        _fontCodePages[_definedFont] = parameter;
                        break;
                }
                return;
            }

            // What is tracked even in RTF that was not in the HTML.
            switch (word)
            {
                case "f" when hasParameter:
                    _state.Font = parameter;
                    return;
                case "deff" when hasParameter:
                    _defaultFont = parameter;
                    if (_state.Font < 0) _state.Font = parameter;
                    return;
                case "plain":
                    _state.Font = _defaultFont;
                    return;
                case "uc" when hasParameter:
                    _state.UnicodeSkip = Math.Clamp(parameter, 0, 16);
                    return;
                case "htmlrtf" when _html:
                    _state.Suppressed = !hasParameter || parameter != 0;
                    return;
            }

            switch (word)
            {
                case "par" or "line":
                    Character("\r\n");
                    break;
                case "tab":
                    Character('\t');
                    break;
                case "lquote":
                    Character('\u2018');
                    break;
                case "rquote":
                    Character('\u2019');
                    break;
                case "ldblquote":
                    Character('\u201C');
                    break;
                case "rdblquote":
                    Character('\u201D');
                    break;
                case "bullet":
                    Character('\u2022');
                    break;
                case "endash":
                    Character('\u2013');
                    break;
                case "emdash":
                    Character('\u2014');
                    break;
                case "enspace":
                    Character('\u2002');
                    break;
                case "emspace":
                    Character('\u2003');
                    break;
                case "qmspace":
                    Character('\u2005');
                    break;
                case "zwj":
                    Character('\u200D');
                    break;
                case "zwnj":
                    Character('\u200C');
                    break;
                case "ltrmark":
                    Character('\u200E');
                    break;
                case "rtlmark":
                    Character('\u200F');
                    break;
                case "u" when hasParameter:
                    Character((char)(ushort)(short)parameter); // -4064 stands for 0xF020
                    if (Visible) _skipCharacters = _state.UnicodeSkip;
                    break;
                default:
                    Character(null); // a word without text: it still stands in for a character after \u
                    break;
            }
        }

        /// <summary>Whether what comes now goes to the output.</summary>
        private readonly bool Visible =>
            !_state.Hidden && !_state.InFontTable && (_state.InHtmlTag || !_state.Suppressed);

        /// <summary>A byte of text, in the code page of the current font; in an HTMLTAG, in the document's.</summary>
        private void Text(byte value)
        {
            if (!Visible) return;
            if (_skipCharacters > 0)
            {
                _skipCharacters--;
                return;
            }
            int codePage = _documentCodePage;
            if (!_state.InHtmlTag && _state.Font >= 0 && _fontCodePages.TryGetValue(_state.Font, out int fontCodePage) && fontCodePage > 0)
                codePage = fontCodePage;
            if (codePage != _pendingCodePage) Flush();
            _pendingCodePage = codePage;
            _pending.Add(value);
        }

        private void Character(char value) => Character(value.ToString());

        /// <summary>Text given as characters, or null for a token without text.</summary>
        private void Character(string? value)
        {
            if (!Visible) return;
            if (_skipCharacters > 0)
            {
                _skipCharacters--;
                return;
            }
            if (value == null) return;
            Flush();
            _output.Append(value);
        }

        /// <summary>Decodes the bytes of text read so far: a character may take more than one byte.</summary>
        private readonly void Flush()
        {
            if (_pending.Count == 0) return;
            var encoding = CodePages.Find(_pendingCodePage) ?? PstReadOptions.Windows1252;
            var bytes = _pending.ToArray();
            _output.Append(encoding.GetString(bytes));
            _pending.Clear();
        }
    }
}
