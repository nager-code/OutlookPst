using System;
using System.Collections.Generic;
using System.Globalization;
using System.Text;
using PstBuilder.Messaging;

namespace PstBuilder.Pim
{
    /// <summary>
    /// In plain words: reads a contact card file (.vcf) and fills in one of our contacts.
    /// Maps a vCard (2.1, 3.0 or 4.0) to a <see cref="ContactItem"/>: the name and its parts, company and
    /// department, up to three e-mail addresses, phone numbers by kind, business, home and other address,
    /// birthday, anniversary, web page, instant messaging address, picture, notes and categories. Only
    /// the first card of a file is read.
    /// </summary>
    public static class VcardMapper
    {
        /// <summary>Parses a vCard byte buffer into a <see cref="ContactItem"/>.</summary>
        public static ContactItem ToContactItem(byte[] vcard)
        {
            if (vcard == null) throw new ArgumentNullException(nameof(vcard));
            return ToContactItem(DecodeText(vcard));
        }

        /// <summary>Parses vCard text into a <see cref="ContactItem"/>.</summary>
        public static ContactItem ToContactItem(string vcard)
        {
            var c = new ContactItem();
            string? formatted = null;
            var emails = new List<string>();

            foreach (var line in ContentLine.Parse(vcard))
            {
                switch (line.Name)
                {
                    case "FN": formatted = line.Value; break;
                    case "N":
                        var parts = line.ListValues(';');
                        c.Surname = Get(parts, 0);
                        c.GivenName = Get(parts, 1);
                        c.MiddleName = Get(parts, 2);
                        c.NamePrefix = Get(parts, 3);
                        c.NameSuffix = Get(parts, 4);
                        break;
                    case "NICKNAME": c.Nickname ??= NullIfEmpty(line.Value); break;
                    case "ORG":
                        var org = line.ListValues(';');
                        c.Company = Get(org, 0);
                        c.Department = Get(org, 1);
                        break;
                    case "TITLE": c.JobTitle = line.Value; break;
                    case "NOTE": c.Notes = line.Value; break;
                    case "EMAIL": if (line.Value.Trim().Length > 0) emails.Add(line.Value.Trim()); break;
                    case "TEL": AddPhone(c, line); break;
                    case "ADR": AddAddress(c, line); break;
                    case "BDAY": c.Birthday ??= ParseDate(line.Value); break;
                    case "ANNIVERSARY":
                    case "X-ANNIVERSARY": c.Anniversary ??= ParseDate(line.Value); break;
                    case "URL": c.WebPage ??= NullIfEmpty(line.Value); break;
                    case "IMPP": c.ImAddress ??= NullIfEmpty(StripScheme(line.Value)); break;
                    case "PHOTO": c.Photo ??= ParsePhoto(line); break;
                    case "CATEGORIES":
                        foreach (var category in line.ListValues(','))
                            if (category.Length > 0 && !c.Categories.Contains(category)) c.Categories.Add(category);
                        break;
                    case "X-MANAGER": c.Manager ??= NullIfEmpty(line.Value); break;
                    case "X-ASSISTANT": c.Assistant ??= NullIfEmpty(line.Value); break;
                    case "X-SPOUSE": c.Spouse ??= NullIfEmpty(line.Value); break;
                    case "END": goto done; // first card only
                }
            }
            done:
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
        private static void AddPhone(ContactItem c, ContentLine line)
        {
            string number = line.Value.Trim();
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
        private static void AddAddress(ContactItem c, ContentLine line)
        {
            var parts = line.ListValues(';');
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

        private static DateTime? ParseDate(string value)
        {
            string v = value.Trim();
            if (v.Length > 10 && v.IndexOf('T') == 10) v = v.Substring(0, 10); // a date with a time: the date
            if (v.Length > 8 && v.IndexOf('T') == 8) v = v.Substring(0, 8);
            return DateTime.TryParseExact(v, new[] { "yyyyMMdd", "yyyy-MM-dd" }, CultureInfo.InvariantCulture, DateTimeStyles.None, out var date)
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

        private static string DecodeText(byte[] bytes)
        {
            // vCard/iCal are UTF-8 by default; tolerate a UTF-8 BOM.
            if (bytes.Length >= 3 && bytes[0] == 0xEF && bytes[1] == 0xBB && bytes[2] == 0xBF)
                return Encoding.UTF8.GetString(bytes, 3, bytes.Length - 3);
            return Encoding.UTF8.GetString(bytes);
        }
    }
}
