using System;
using OutlookPst.Ltp;

namespace OutlookPst.Messaging;

/// <summary>
/// An address as a message gives it: the sender, the author or someone to reply to. Exchange gives its own addresses
/// as X.500 names ("/O=ORG/OU=SITE/CN=RECIPIENTS/CN=NAME", address type EX); <see cref="SmtpAddress"/> gives the
/// SMTP address when the message has it.
/// </summary>
public class PstAddress
{
    internal PstAddress(string? displayName, string? emailAddress, string? addressType, string? smtpAddress)
    {
        DisplayName = NullIfEmpty(displayName);
        EmailAddress = NullIfEmpty(emailAddress);
        AddressType = NullIfEmpty(addressType);
        SmtpAddress = NullIfEmpty(smtpAddress) ?? (LooksLikeSmtp(EmailAddress, AddressType) ? EmailAddress : null);
    }

    /// <summary>The name shown for the address; null when not given.</summary>
    public string? DisplayName { get; }

    /// <summary>The address in the form of its <see cref="AddressType"/>; null when not given.</summary>
    public string? EmailAddress { get; }

    /// <summary>The kind of address, such as SMTP or EX; null when not given.</summary>
    public string? AddressType { get; }

    /// <summary>
    /// The SMTP address: the one the message gives for it, or <see cref="EmailAddress"/> when that is one. Null when
    /// neither is.
    /// </summary>
    public string? SmtpAddress { get; }

    /// <inheritdoc/>
    public override string ToString() =>
        DisplayName == null ? EmailAddress ?? string.Empty
        : EmailAddress == null ? DisplayName
        : $"{DisplayName} <{SmtpAddress ?? EmailAddress}>";

    /// <summary>An address made of the four values, or null when it has neither a name nor an address.</summary>
    internal static PstAddress? Create(string? displayName, string? emailAddress, string? addressType, string? smtpAddress)
    {
        var address = new PstAddress(displayName, emailAddress, addressType, smtpAddress);
        return address.DisplayName == null && address.EmailAddress == null && address.SmtpAddress == null ? null : address;
    }

    internal static string? NullIfEmpty(string? value) => string.IsNullOrWhiteSpace(value) ? null : value;

    private static bool LooksLikeSmtp(string? address, string? type)
    {
        if (address == null) return false;
        if (type != null) return string.Equals(type, "SMTP", StringComparison.OrdinalIgnoreCase);
        return address.IndexOf('@') > 0 && address[0] != '/';
    }
}

/// <summary>A recipient of a message, from its recipient table (MS-PST 2.4.5.2).</summary>
public sealed class PstRecipient : PstAddress
{
    /// <summary>PidTagSmtpAddress.</summary>
    private const ushort SmtpAddressId = 0x39FE;

    internal PstRecipient(TableRow row, string? displayName, string? emailAddress, string? addressType, string? smtpAddress, int type)
        : base(displayName, emailAddress, addressType, smtpAddress)
    {
        Row = row;
        // Bit 0x10000000 marks a recipient to send to again; the role is in the low bits.
        Type = (PstRecipientType)(type & 0x0FFFFFFF);
    }

    /// <summary>The role of the recipient: To, Cc or Bcc.</summary>
    public PstRecipientType Type { get; }

    /// <summary>The row of the recipient table, for the columns the members of this class do not give.</summary>
    public TableRow Row { get; }

    internal static PstRecipient Read(TableRow row, System.Text.Encoding encoding)
    {
        string? Text(ushort id) => row.TryGetValue(id, out var value) ? ValueReader.String(value, encoding) : null;
        int type = row.TryGetValue(PropertyTags.RecipientType, out var typeValue) ? ValueReader.Int32(typeValue) ?? 1 : 1;
        return new PstRecipient(row, Text(PropertyTags.DisplayName), Text(PropertyTags.EmailAddress), Text(PropertyTags.AddressType), Text(SmtpAddressId), type);
    }
}
