using System;
using System.IO;
using OutlookPst.Foundation;
using OutlookPst.Ltp;
using OutlookPst.Ndb;

namespace OutlookPst.Messaging;

/// <summary>
/// An attachment of a message (MS-PST 2.4.6): a file, an attached message or an OLE object. Its properties are read
/// when first asked for, its content only when asked for.
/// </summary>
public sealed class PstAttachment
{
    /// <summary>PidTagAttachContentLocation.</summary>
    private const ushort ContentLocationId = 0x3713;

    /// <summary>attRenderedInBody (PidTagAttachFlags): the body shows the attachment.</summary>
    private const int RenderedInBody = 0x04;

    /// <summary>How deep messages attached in one another are read.</summary>
    private const int MaxAttachedDepth = 100;

    private readonly PstMessage _message;
    private PropertyContext? _properties;

    internal PstAttachment(PstMessage message, Nid nid)
    {
        _message = message;
        Nid = nid;
    }

    /// <summary>The ID of the attachment's subnode in its message.</summary>
    public Nid Nid { get; }

    /// <summary>The properties of the attachment, for those the members of this class do not give.</summary>
    /// <exception cref="PstFormatException">The attachment is damaged or missing.</exception>
    public PropertyContext Properties => ValueReader.Once(ref _properties, this, static attachment => attachment.ReadProperties());

    /// <summary>How the attachment holds its content (PidTagAttachMethod).</summary>
    public PstAttachMethod Method => (PstAttachMethod)(ValueReader.Int32(Find(PropertyTags.AttachMethod)) ?? 0);

    /// <summary>
    /// The name of the file: the long name (PidTagAttachLongFilename) or else the short one (PidTagAttachFilename);
    /// null when neither is given, as for most attached messages. It is the name as the file has it, which whoever
    /// wrote the file chose: it can hold a path ("../../.ssh/authorized_keys"), control characters or characters that
    /// show its end in another order ("Rechnung", U+202E, "fdp.exe" shows as "Rechnungexe.pdf"). To save the
    /// attachment, use <see cref="SafeFileName"/>.
    /// </summary>
    public string? FileName =>
        PstAddress.NullIfEmpty(Text(PropertyTags.AttachLongFilename)) ?? PstAddress.NullIfEmpty(Text(PropertyTags.AttachFilename));

    /// <summary>
    /// A name to save the attachment under in a folder of one's choice, never null or empty: of
    /// <see cref="FileName"/> (or else <see cref="DisplayName"/>) the last part of a path, without control characters
    /// and characters that set the direction text is shown in, with "_" for what Windows does not take in a file
    /// name, with "_" before a name of a device (CON, NUL, COM1 and the like), at most 255 characters, and
    /// "attachment" when nothing is left. Names of different attachments can be the same.
    /// </summary>
    public string SafeFileName =>
        AttachmentNames.ForSaving(FileName is { } file ? AttachmentNames.Clean(file) : DisplayName);

    /// <summary>The name shown for the attachment (PidTagDisplayName); for an attached message, often its subject.</summary>
    public string? DisplayName => PstAddress.NullIfEmpty(Text(PropertyTags.DisplayName));

    /// <summary>The MIME type (PidTagAttachMimeTag), such as image/png; null when not given.</summary>
    public string? MimeType => PstAddress.NullIfEmpty(Text(PropertyTags.AttachMimeTag));

    /// <summary>The content ID (PidTagAttachContentId) with which an HTML body refers to the attachment ("cid:").</summary>
    public string? ContentId => PstAddress.NullIfEmpty(Text(PropertyTags.AttachContentId));

    /// <summary>The content location (PidTagAttachContentLocation) with which an HTML body may refer to the attachment.</summary>
    public string? ContentLocation => PstAddress.NullIfEmpty(Text(ContentLocationId));

    /// <summary>The flags of the attachment (PidTagAttachFlags).</summary>
    public int Flags => ValueReader.Int32(Find(PropertyTags.AttachFlags)) ?? 0;

    /// <summary>Whether the body shows the attachment, as a picture in an HTML body does (attRenderedInBody).</summary>
    public bool IsRenderedInBody => (Flags & RenderedInBody) != 0;

    /// <summary>Whether the attachment is hidden from the attachment list (PidTagAttachmentHidden).</summary>
    public bool IsHidden => ValueReader.Boolean(Find(PropertyTags.AttachmentHidden)) ?? false;

    /// <summary>Whether the attachment is the picture of the contact it is attached to (PidTagAttachmentContactPhoto).</summary>
    public bool IsContactPhoto => ValueReader.Boolean(Find(PropertyTags.AttachmentContactPhoto)) ?? false;

    /// <summary>Where an RTF body shows the attachment (PidTagRenderingPosition); -1 for nowhere.</summary>
    public int RenderingPosition => ValueReader.Int32(Find(PropertyTags.RenderingPosition)) ?? -1;

    /// <summary>
    /// The size of the attachment as the writer computed it (PidTagAttachSize): its content and its properties.
    /// <see cref="ContentLength"/> gives the length of the content.
    /// </summary>
    public long Size => ValueReader.Int64(Find(PropertyTags.AttachSize)) ?? 0;

    /// <summary>Whether the attachment is a message, which <see cref="OpenMessage"/> reads.</summary>
    public bool IsMessage => Method == PstAttachMethod.EmbeddedMessage && Find(PropertyTags.AttachDataObject) is { Type: PropertyType.Object };

    /// <summary>
    /// The length of the content in bytes (PidTagAttachDataBinary, or the data of an OLE object); 0 for an attachment
    /// without content.
    /// </summary>
    /// <remarks>An attached message has no content of this kind: its length is 0, so that a list of the attachments
    /// with their lengths needs no check of <see cref="IsMessage"/>.</remarks>
    /// <exception cref="PstFormatException">The attachment is damaged.</exception>
    public long ContentLength =>
        !IsMessage && Content is { } content ? content.Type == PropertyType.Object ? ObjectData.Length : content.Length : 0;

    /// <summary>Opens a stream over the content, which is read as the stream is read.</summary>
    /// <exception cref="InvalidOperationException">The attachment is a message: read it with <see cref="OpenMessage"/>.</exception>
    /// <exception cref="PstFormatException">The attachment is damaged.</exception>
    public Stream OpenRead()
    {
        var content = Content;
        if (content == null) return new MemoryStream(Array.Empty<byte>(), writable: false);
        return content.Type == PropertyType.Object ? ObjectData.OpenRead() : content.OpenRead();
    }

    /// <summary>The content as an array.</summary>
    /// <exception cref="InvalidOperationException">The attachment is a message: read it with <see cref="OpenMessage"/>.</exception>
    /// <exception cref="PstValueTooLargeException">The content is larger than <see cref="PstReadOptions.MaxValueLength"/>.</exception>
    /// <exception cref="PstFormatException">The attachment is damaged.</exception>
    public byte[] GetContent()
    {
        var content = Content;
        if (content == null) return Array.Empty<byte>();
        return content.Type == PropertyType.Object ? ObjectData.ToArray() : content.GetRawBytes();
    }

    /// <summary>Reads the attached message.</summary>
    /// <remarks>
    /// Messages attached in one another are read up to 100 deep, deeper than any mail is and than a PST this library
    /// writes (64 levels). A damaged file can attach a message in itself, which a walk
    /// down the attached messages would follow without end.
    /// </remarks>
    /// <exception cref="InvalidOperationException">The attachment is not a message (<see cref="IsMessage"/>).</exception>
    /// <exception cref="PstFormatException">
    /// The attached message is damaged, or it would be attached more than 100 deep, as when a message is attached in
    /// itself.
    /// </exception>
    public PstMessage OpenMessage()
    {
        if (!IsMessage) throw new InvalidOperationException("The attachment is not a message.");
        if (_message.AttachedDepth >= MaxAttachedDepth)
            throw new PstFormatException(
                $"The file is damaged: messages are attached in one another more than {MaxAttachedDepth} deep, as when a message is attached in itself.");
        return new PstMessage(_message.Store, Find(PropertyTags.AttachDataObject)!.GetObjectNode(), _message.AttachedDepth + 1);
    }

    /// <inheritdoc/>
    public override string ToString() => $"Attachment {Nid}";

    /// <summary>The value that holds the content, or null for none; an attached message has none to read as bytes.</summary>
    private PropertyValue? Content
    {
        get
        {
            if (IsMessage) throw new InvalidOperationException("The attachment is a message: read it with OpenMessage.");
            return Find(PropertyTags.AttachDataBinary) is { Type: PropertyType.Binary or PropertyType.Object } value ? value : null;
        }
    }

    /// <summary>The data of an OLE object: the subnode the object value refers to.</summary>
    private NodeData ObjectData => Find(PropertyTags.AttachDataObject)!.GetObjectNode().ReadData();

    private PropertyContext ReadProperties() => _message.Node.TryGetSubnode(Nid, out var node)
        ? PropertyContext.Read(node)
        : throw new PstFormatException($"The file is damaged: message {_message.Nid} lists attachment {Nid}, which it does not have.");

    private string? Text(ushort id) => ValueReader.String(Find(id), _message.Encoding);

    private PropertyValue? Find(ushort id) => Properties.TryGetValue(id, out var value) ? value : null;
}
