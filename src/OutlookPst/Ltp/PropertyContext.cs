using System;
using System.Buffers.Binary;
using System.Collections.Generic;
using System.Diagnostics.CodeAnalysis;
using OutlookPst.Foundation;
using OutlookPst.Ndb;

namespace OutlookPst.Ltp;

/// <summary>
/// Reads a property context (PC, MS-PST 2.3.3): the properties of a store, folder, message or attachment, kept in a
/// B-tree on the node's heap with the property ID as key. Small values lie in the B-tree record itself, larger ones
/// in the heap, values too large for the heap in subnodes.
/// </summary>
public sealed class PropertyContext
{
    /// <summary>The client signature of the heap of a property context.</summary>
    public const byte ClientSignature = 0xBC;

    private readonly Dictionary<ushort, PropertyValue> _values;

    private PropertyContext(Node node, Dictionary<ushort, PropertyValue> values)
    {
        Node = node;
        _values = values;
    }

    /// <summary>The node the properties belong to.</summary>
    public Node Node { get; }

    /// <summary>The number of properties.</summary>
    public int Count => _values.Count;

    /// <summary>The properties, in the order the file lists them: by ID, in a file that is not damaged.</summary>
    public IEnumerable<PropertyValue> Values => _values.Values;

    /// <summary>Reads the property context of a node.</summary>
    public static PropertyContext Read(Node node)
    {
        var heap = HeapOnNode.Read(node);
        if (heap.ClientSignature != ClientSignature)
            throw new PstFormatException($"The file is damaged: {node} holds no property context (heap type 0x{heap.ClientSignature:X2}).");
        var tree = BTreeOnHeap.Read(heap, heap.UserRoot);
        if (tree.KeySize != 2 || tree.DataSize != 6)
            throw new PstFormatException($"The file is damaged: the property context of {node} has records of {tree.KeySize} + {tree.DataSize} bytes.");

        var values = new Dictionary<ushort, PropertyValue>();
        foreach (var record in tree.ReadAll())
        {
            // PC BTH record (MS-PST 2.3.3.3): wPropId, wPropType, dwValueHnid.
            ushort id = BinaryPrimitives.ReadUInt16LittleEndian(record.Key.Span);
            var data = record.Data;
            var type = (PropertyType)BinaryPrimitives.ReadUInt16LittleEndian(data.Span);
            var tag = new PropertyTag(id, type);

            PropertyValue value;
            int size = PropertyTypes.FixedSize(type);
            if (size is >= 0 and <= 4)
                value = new PropertyValue(tag, data.Slice(2, size), node);
            else
                value = Resolve(tag, BinaryPrimitives.ReadUInt32LittleEndian(data.Span.Slice(2)), heap, node);
            values[id] = value;
        }
        return new PropertyContext(node, values);
    }

    /// <summary>Gets a property by its ID.</summary>
    public bool TryGetValue(ushort id, [NotNullWhen(true)] out PropertyValue? value) => _values.TryGetValue(id, out value);

    /// <summary>True when the node has the property.</summary>
    public bool Contains(ushort id) => _values.ContainsKey(id);

    /// <summary>Gets a property by its ID.</summary>
    /// <exception cref="KeyNotFoundException">The node does not have the property.</exception>
    public PropertyValue Get(ushort id) =>
        _values.TryGetValue(id, out var value) ? value : throw new KeyNotFoundException($"{Node} has no property 0x{id:X4}.");

    /// <summary>
    /// Makes the value an HNID refers to (MS-PST 2.3.3.2): zero for an empty value, a heap item when its type bits are
    /// zero, otherwise a subnode of <paramref name="owner"/>.
    /// </summary>
    internal static PropertyValue Resolve(PropertyTag tag, uint hnid, HeapOnNode heap, Node owner)
    {
        if (hnid == 0)
            return new PropertyValue(tag, ReadOnlyMemory<byte>.Empty, owner);
        if (Hnid.IsHid(hnid))
            return new PropertyValue(tag, heap.GetItem(new Hid(hnid)), owner);
        return new PropertyValue(tag, new Nid(hnid), owner);
    }
}
