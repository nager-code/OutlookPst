using System;

namespace OutlookPst.Ltp;

/// <summary>
/// MAPI property types (PtypXxx, [MS-OXCDATA] 2.11.1). A multi-valued type is its single-valued type with
/// <see cref="PropertyTypes.MultipleFlag"/> set.
/// </summary>
public enum PropertyType : ushort
{
    /// <summary>No type given (PtypUnspecified).</summary>
    Unspecified = 0x0000,
    /// <summary>No value (PtypNull).</summary>
    Null = 0x0001,
    /// <summary>2-byte signed integer.</summary>
    Integer16 = 0x0002,
    /// <summary>4-byte signed integer.</summary>
    Integer32 = 0x0003,
    /// <summary>4-byte floating point.</summary>
    Floating32 = 0x0004,
    /// <summary>8-byte floating point.</summary>
    Floating64 = 0x0005,
    /// <summary>8-byte currency: a signed integer in ten-thousandths.</summary>
    Currency = 0x0006,
    /// <summary>8-byte application time: days since 30 December 1899 as a floating-point number.</summary>
    AppTime = 0x0007,
    /// <summary>4-byte error code.</summary>
    ErrorCode = 0x000A,
    /// <summary>1-byte boolean (stored inline as a 4-byte slot).</summary>
    Boolean = 0x000B,
    /// <summary>An object stored in a subnode, such as a message attached to a message (PtypObject).</summary>
    Object = 0x000D,
    /// <summary>8-byte signed integer.</summary>
    Integer64 = 0x0014,
    /// <summary>8-bit string in a code page (PtypString8).</summary>
    String8 = 0x001E,
    /// <summary>Unicode (UTF-16LE) string.</summary>
    String = 0x001F,
    /// <summary>8-byte FILETIME: 100-nanosecond intervals since 1 January 1601, UTC.</summary>
    Time = 0x0040,
    /// <summary>16-byte GUID.</summary>
    Guid = 0x0048,
    /// <summary>A server ID: a binary value with a count in front (PtypServerId).</summary>
    ServerId = 0x00FB,
    /// <summary>A restriction (PtypRestriction), stored as binary.</summary>
    Restriction = 0x00FD,
    /// <summary>Rule actions (PtypRuleAction), stored as binary.</summary>
    RuleAction = 0x00FE,
    /// <summary>Binary blob.</summary>
    Binary = 0x0102,
    /// <summary>Multiple 16-bit integers.</summary>
    MultipleInteger16 = 0x1002,
    /// <summary>Multiple 32-bit integers (PtypMultipleInteger32). Stored variable-length (HNID).</summary>
    MultipleInteger32 = 0x1003,
    /// <summary>Multiple 4-byte floating-point numbers.</summary>
    MultipleFloating32 = 0x1004,
    /// <summary>Multiple 8-byte floating-point numbers.</summary>
    MultipleFloating64 = 0x1005,
    /// <summary>Multiple currency values.</summary>
    MultipleCurrency = 0x1006,
    /// <summary>Multiple application times.</summary>
    MultipleAppTime = 0x1007,
    /// <summary>Multiple 64-bit integers.</summary>
    MultipleInteger64 = 0x1014,
    /// <summary>Multiple 8-bit strings.</summary>
    MultipleString8 = 0x101E,
    /// <summary>Multiple Unicode strings (PtypMultipleString). Stored variable-length (HNID); see
    /// <see cref="Property.EncodeMultipleUnicode"/> for the value layout.</summary>
    MultipleString = 0x101F,
    /// <summary>Multiple FILETIMEs.</summary>
    MultipleTime = 0x1040,
    /// <summary>Multiple GUIDs.</summary>
    MultipleGuid = 0x1048,
    /// <summary>Multiple binary blobs (PtypMultipleBinary). Stored variable-length (HNID).</summary>
    MultipleBinary = 0x1102,
}

/// <summary>Classification helpers for how a property value is stored in a PC/TC.</summary>
public static class PropertyTypes
{
    /// <summary>The bit that marks a multi-valued type.</summary>
    public const ushort MultipleFlag = 0x1000;

    /// <summary>
    /// Returns the fixed size in bytes for a fixed-length type, or -1 for variable-length types
    /// (String/String8/Binary and multi-valued variants).
    /// </summary>
    public static int FixedSize(PropertyType type)
    {
        switch (type)
        {
            case PropertyType.Integer16: return 2;
            case PropertyType.Integer32: return 4;
            case PropertyType.Floating32: return 4;
            case PropertyType.ErrorCode: return 4;
            case PropertyType.Boolean: return 1;
            case PropertyType.Floating64: return 8;
            case PropertyType.Currency: return 8;
            case PropertyType.AppTime: return 8;
            case PropertyType.Integer64: return 8;
            case PropertyType.Time: return 8;
            case PropertyType.Guid: return 16;
            default: return -1; // variable
        }
    }

    /// <summary>
    /// True when a PC stores the value directly in the 4-byte dwValueHnid slot (fixed types ≤ 4 bytes).
    /// All other types are referenced via an HNID.
    /// </summary>
    public static bool IsInlineInPc(PropertyType type)
    {
        int size = FixedSize(type);
        return size >= 0 && size <= 4;
    }

    /// <summary>True for a multi-valued type.</summary>
    public static bool IsMultiple(PropertyType type) => ((ushort)type & MultipleFlag) != 0;

    /// <summary>The type of one value of a multi-valued type; a single-valued type as it is.</summary>
    public static PropertyType ElementType(PropertyType type) => (PropertyType)((ushort)type & ~MultipleFlag);
}

/// <summary>
/// A property tag: the property's ID in the upper 16 bits and its <see cref="PropertyType"/> in the lower 16. IDs
/// from 0x8000 on are named properties, which the name-to-ID map of each file resolves.
/// </summary>
public readonly struct PropertyTag : IEquatable<PropertyTag>
{
    /// <summary>Creates a tag from a property ID and a type.</summary>
    public PropertyTag(ushort id, PropertyType type) => Value = ((uint)id << 16) | (ushort)type;

    /// <summary>Creates a tag from its 32-bit value.</summary>
    public PropertyTag(uint value) => Value = value;

    /// <summary>The 32-bit value of the tag.</summary>
    public uint Value { get; }

    /// <summary>The property ID.</summary>
    public ushort Id => (ushort)(Value >> 16);

    /// <summary>The property type.</summary>
    public PropertyType Type => (PropertyType)(ushort)Value;

    /// <summary>True for a named property (ID 0x8000 or above).</summary>
    public bool IsNamed => Id >= 0x8000;

    /// <inheritdoc/>
    public bool Equals(PropertyTag other) => Value == other.Value;

    /// <inheritdoc/>
    public override bool Equals(object? obj) => obj is PropertyTag other && Equals(other);

    /// <inheritdoc/>
    public override int GetHashCode() => (int)Value;

    /// <summary>Equality operator.</summary>
    public static bool operator ==(PropertyTag a, PropertyTag b) => a.Value == b.Value;

    /// <summary>Inequality operator.</summary>
    public static bool operator !=(PropertyTag a, PropertyTag b) => a.Value != b.Value;

    /// <inheritdoc/>
    public override string ToString() => $"0x{Value:X8}";
}
