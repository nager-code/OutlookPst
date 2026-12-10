using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using OutlookPst.Messaging;

namespace OutlookPst.Pim;

/// <summary>
/// Maps a vCard (2.1, 3.0 or 4.0) to a <see cref="ContactItem"/>: the name and its parts, company and
/// department, up to three e-mail addresses, phone numbers by kind, business, home and other address,
/// birthday, anniversary, web page, instant messaging address, picture, notes and categories. Only
/// the first card of a file is read.
/// </summary>
/// <remarks>
/// A card in version 2.1 is read with what that version allows: values in quoted-printable, a
/// CHARSET on a line, and a file in a Windows codepage instead of UTF-8, which is how Outlook writes
/// its cards. Bytes that are not UTF-8 and name no charset are read as Windows-1252. A backslash is
/// text in version 2.1 (only "\;" in a name or an address is a semicolon) and an escape from 3.0 on.
/// </remarks>
public static class VcardMapper
{
    /// <summary>Parses a vCard byte buffer into a <see cref="ContactItem"/>.</summary>
    public static ContactItem ToContactItem(byte[] vcard)
    {
        if (vcard == null) throw new ArgumentNullException(nameof(vcard));
        return ToContact(ContentLine.Parse(vcard));
    }

    /// <summary>Parses vCard text into a <see cref="ContactItem"/>.</summary>
    public static ContactItem ToContactItem(string vcard)
    {
        if (vcard == null) throw new ArgumentNullException(nameof(vcard));
        return ToContact(ContentLine.Parse(vcard));
    }

    private static ContactItem ToContact(IEnumerable<ContentLine> all)
    {
        // The lines of the first card. Its version decides what a backslash is, and VERSION need not
        // come first in a card of version 3.0.
        var lines = new List<ContentLine>();
        foreach (var line in all)
        {
            if (line.Name == "END") break;
            lines.Add(line);
        }
        string? version = lines.Find(l => l.Name == "VERSION")?.RawValue.Trim();
        // A card of version 2.1 knows no escapes but "\;" in a list: "C:\new" is what it says.
        bool legacy = version != null && version.StartsWith("2.", StringComparison.Ordinal);

        var c = new ContactItem();
        string? formatted = null;
        var emails = new List<string>();
        var categories = new HashSet<string>(); // a set, so a long list is not searched again for each entry

        foreach (var line in lines)
        {
            string value = line.Text(legacy);
            switch (line.Name)
            {
                case "FN": formatted = value; break;
                case "N":
                    var parts = line.ListValues(';', legacy);
                    c.Surname = Get(parts, 0);
                    c.GivenName = Get(parts, 1);
                    c.MiddleName = Get(parts, 2);
                    c.NamePrefix = Get(parts, 3);
                    c.NameSuffix = Get(parts, 4);
                    break;
                case "NICKNAME": c.Nickname ??= NullIfEmpty(value); break;
                case "ORG":
                    var org = line.ListValues(';', legacy);
                    c.Company = Get(org, 0);
                    c.Department = Get(org, 1);
                    break;
                case "TITLE": c.JobTitle = value; break;
                case "NOTE": c.Notes = value; break;
                case "EMAIL": if (value.Trim().Length > 0) emails.Add(value.Trim()); break;
                case "TEL": AddPhone(c, line, value); break;
                case "ADR": AddAddress(c, line, legacy); break;
                case "BDAY": c.Birthday ??= ParseDate(value); break;
                case "ANNIVERSARY":
                case "X-ANNIVERSARY": c.Anniversary ??= ParseDate(value); break;
                case "URL": c.WebPage ??= NullIfEmpty(value); break;
                case "IMPP": c.ImAddress ??= NullIfEmpty(StripScheme(value)); break;
                case "PHOTO": c.Photo ??= ParsePhoto(line); break;
                case "CATEGORIES":
                    foreach (var category in line.ListValues(',', legacy))
                        if (category.Length > 0 && categories.Add(category)) c.Categories.Add(category);
                    break;
                case "X-MANAGER": c.Manager ??= NullIfEmpty(value); break;
                case "X-ASSISTANT": c.Assistant ??= NullIfEmpty(value); break;
                case "X-SPOUSE": c.Spouse ??= NullIfEmpty(value); break;
            }
        }
        c.Email = Get(emails, 0);
        c.Email2 = Get(emails, 1);
        c.Email3 = Get(emails, 2);
        c.DisplayName = !string.IsNullOrEmpty(formatted)
            ? formatted!
            : string.Join(" ", c.GivenName, c.Surname).Trim();
        return c;
    }

    // The kind of a number is in its TYPE: a cell phone, a fax, at home or at work. A number with no
    // kind is a business number, as the first one on a card usually is.
    private static void AddPhone(ContactItem c, ContentLine line, string value)
    {
        string number = value.Trim();
        if (number.StartsWith("tel:", StringComparison.OrdinalIgnoreCase)) number = number.Substring(4);
        if (number.Length == 0) return;

        if (line.TypeContains("CELL")) c.MobilePhone ??= number;
        else if (line.TypeContains("FAX")) c.BusinessFax ??= number;
        else if (line.TypeContains("HOME")) c.HomePhone ??= number;
        else if (line.TypeContains("WORK") || line.Param("TYPE") == null || line.TypeContains("VOICE"))
        {
            if (c.BusinessPhone == null) c.BusinessPhone = number;
            else c.BusinessPhone2 ??= number;
        }
        else c.OtherPhone ??= number;
    }

    // ADR is: post office box; extended address; street; city; region; postal code; country.
    private static void AddAddress(ContactItem c, ContentLine line, bool legacy)
    {
        var parts = line.ListValues(';', legacy);
        var lines = new List<string>();
        foreach (int i in new[] { 2, 1, 0 })
            if (Get(parts, i) != null) lines.Add(Get(parts, i)!);
        var address = new PostalAddress
        {
            Street = lines.Count > 0 ? string.Join("\r\n", lines) : null,
            City = Get(parts, 3),
            State = Get(parts, 4),
            PostalCode = Get(parts, 5),
            Country = Get(parts, 6),
        };
        if (address.IsEmpty) return;

        if (line.TypeContains("HOME")) c.HomeAddress ??= address;
        else if (line.TypeContains("WORK") || line.Param("TYPE") == null) c.BusinessAddress ??= address;
        else c.OtherAddress ??= address;
    }

    private static readonly string[] DateFormats = { "yyyyMMdd", "yyyy-MM-dd" };

    private static DateTime? ParseDate(string value)
    {
        string v = value.Trim();
        if (v.Length > 10 && v.IndexOf('T') == 10) v = v.Substring(0, 10); // a date with a time: the date
        if (v.Length > 8 && v.IndexOf('T') == 8) v = v.Substring(0, 8);
        // A PST holds no day before 1601, so an earlier one is treated like one that cannot be read.
        return DateTime.TryParseExact(v, DateFormats, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date) && date.Year >= 1601
            ? DateTime.SpecifyKind(date, DateTimeKind.Utc)
            : (DateTime?)null;
    }

    // A picture is given inline, as base64 (3.0: ENCODING=b, 2.1: ENCODING=BASE64) or as a data: URI
    // (4.0). A picture that is only a link is not fetched.
    private static byte[]? ParsePhoto(ContentLine line)
    {
        string value = line.RawValue.Trim();
        if (value.StartsWith("data:", StringComparison.OrdinalIgnoreCase))
        {
            int comma = value.IndexOf(',');
            if (comma < 0 || value.IndexOf(";base64", StringComparison.OrdinalIgnoreCase) < 0) return null;
            value = value.Substring(comma + 1);
        }
        else if (line.Param("ENCODING") == null)
        {
            return null;
        }

        try
        {
            var bytes = Convert.FromBase64String(value.Replace(" ", string.Empty));
            return bytes.Length > 0 ? bytes : null;
        }
        catch (FormatException)
        {
            return null;
        }
    }

    private static string StripScheme(string value)
    {
        int colon = value.IndexOf(':');
        return colon > 0 && colon < 12 ? value.Substring(colon + 1) : value;
    }

    private static string? NullIfEmpty(string value) => value.Trim().Length > 0 ? value.Trim() : null;

    private static string? Get(IReadOnlyList<string> list, int i) => i < list.Count && list[i].Length > 0 ? list[i] : null;
}
