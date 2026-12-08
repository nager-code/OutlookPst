using System;
using System.Collections.Generic;
using System.Linq;
using PstBuilder.Foundation;

namespace PstBuilder.Ndb
{
    /// <summary>An entry in a leaf subnode block (SLENTRY). MS-PST 2.2.2.8.3.3.1.1.</summary>
    public readonly struct SlEntry
    {
        /// <summary>The subnode's local NID (the BTree key within the node's subnode tree).</summary>
        public Nid Nid { get; }
        /// <summary>BID of the subnode's data block.</summary>
        public Bid BidData { get; }
        /// <summary>BID of the subnode's own nested subnode block (0 if none).</summary>
        public Bid BidSub { get; }

        /// <summary>Creates a subnode leaf entry.</summary>
        public SlEntry(Nid nid, Bid bidData, Bid bidSub)
        {
            Nid = nid;
            BidData = bidData;
            BidSub = bidSub;
        }
    }

    /// <summary>An entry in an intermediate subnode block (SIENTRY). MS-PST 2.2.2.8.3.3.2.1.</summary>
    public readonly struct SiEntry
    {
        /// <summary>The key: the smallest NID in the SLBLOCK this entry points to.</summary>
        public Nid Nid { get; }
        /// <summary>BID of the SLBLOCK.</summary>
        public Bid Bid { get; }

        /// <summary>Creates a subnode intermediate entry.</summary>
        public SiEntry(Nid nid, Bid bid)
        {
            Nid = nid;
            Bid = bid;
        }
    }

    /// <summary>
    /// In plain words: a message's "side-boxes" list — small attached things (like recipients and
    /// attachments) hung off the message, each with its own little name tag.
    /// Builds the subnode BTree of a node: a single leaf block (SLBLOCK, MS-PST 2.2.2.8.3.3.1) while the
    /// entries fit, otherwise several leaves under one intermediate block (SIBLOCK, MS-PST 2.2.2.8.3.3.2).
    /// All of them are internal blocks (staged with the internal flag set). Entries are sorted by NID.
    /// The format knows no level above the SIBLOCK.
    /// </summary>
    public static class SubnodeBlockBuilder
    {
        private const int HeaderSize = 8;   // btype + cLevel + cEnt + dwPadding
        private const int EntrySize = 24;   // nid + bidData + bidSub
        private const int SiEntrySize = 16; // nid + bid

        /// <summary>The most SLENTRYs one SLBLOCK holds (340).</summary>
        public const int MaxSlEntries = (PstConstants.MaxBlockDataSize - HeaderSize) / EntrySize;
        /// <summary>The most SIENTRYs one SIBLOCK holds (510).</summary>
        public const int MaxSiEntries = (PstConstants.MaxBlockDataSize - HeaderSize) / SiEntrySize;

        /// <summary>
        /// Stages the subnode BTree for the given entries and returns the BID of its root: the one
        /// SLBLOCK, or the SIBLOCK above the SLBLOCKs when the entries exceed one leaf.
        /// </summary>
        public static Bid Build(NdbWriter ndb, IReadOnlyList<SlEntry> entries)
        {
            if (ndb == null) throw new ArgumentNullException(nameof(ndb));
            if (entries == null || entries.Count == 0)
                throw new ArgumentException("A subnode block needs at least one entry.", nameof(entries));
            if (entries.Count <= MaxSlEntries)
                return ndb.AddBlock(BuildSlBlock(entries), isInternal: true);
            if (entries.Count > (long)MaxSlEntries * MaxSiEntries)
                throw new NotSupportedException(
                    $"{entries.Count} subnodes exceed what one SIBLOCK can address ({MaxSlEntries * MaxSiEntries}).");

            var sorted = entries.OrderBy(e => e.Nid.Value).ToList();
            var leaves = new List<SiEntry>((sorted.Count + MaxSlEntries - 1) / MaxSlEntries);
            for (int i = 0; i < sorted.Count; i += MaxSlEntries)
            {
                var chunk = sorted.GetRange(i, Math.Min(MaxSlEntries, sorted.Count - i));
                // The SIENTRY key is the first (smallest) NID of the leaf it points to.
                leaves.Add(new SiEntry(chunk[0].Nid, ndb.AddBlock(BuildSlBlock(chunk), isInternal: true)));
            }
            return ndb.AddBlock(BuildSiBlock(leaves), isInternal: true);
        }

        /// <summary>Serializes an intermediate SIBLOCK from the given entries (one per SLBLOCK).</summary>
        public static byte[] BuildSiBlock(IReadOnlyList<SiEntry> entries)
        {
            if (entries == null || entries.Count == 0)
                throw new ArgumentException("A subnode block needs at least one entry.", nameof(entries));
            if (entries.Count > MaxSiEntries)
                throw new NotSupportedException($"{entries.Count} entries exceed one SIBLOCK ({MaxSiEntries}).");

            var sorted = entries.OrderBy(e => e.Nid.Value).ToList();
            var buffer = new byte[HeaderSize + sorted.Count * SiEntrySize];
            var w = new SpanWriter(buffer);
            w.WriteByte(0x02);                  // btype (SL/SI)
            w.WriteByte(0x01);                  // cLevel = 1 (intermediate)
            w.WriteUInt16((ushort)sorted.Count);// cEnt
            w.WriteUInt32(0);                   // dwPadding
            foreach (var e in sorted)
            {
                w.WriteUInt64(e.Nid.Value);     // nid (zero-extended to 8 bytes)
                w.WriteBid(e.Bid);
            }
            return buffer;
        }

        /// <summary>Serializes a leaf SLBLOCK from the given subnode entries.</summary>
        public static byte[] BuildSlBlock(IReadOnlyList<SlEntry> entries)
        {
            if (entries == null || entries.Count == 0)
                throw new ArgumentException("A subnode block needs at least one entry.", nameof(entries));

            var sorted = entries.OrderBy(e => e.Nid.Value).ToList();
            if (sorted.Count > MaxSlEntries)
                throw new NotSupportedException($"{sorted.Count} entries exceed one SLBLOCK ({MaxSlEntries}); use Build.");
            int raw = HeaderSize + sorted.Count * EntrySize;

            var buffer = new byte[raw];
            var w = new SpanWriter(buffer);
            w.WriteByte(0x02);                  // btype (SL/SI)
            w.WriteByte(0x00);                  // cLevel = 0 (leaf)
            w.WriteUInt16((ushort)sorted.Count);// cEnt
            w.WriteUInt32(0);                   // dwPadding
            foreach (var e in sorted)
            {
                w.WriteUInt64(e.Nid.Value);     // nid (zero-extended to 8 bytes)
                w.WriteBid(e.BidData);
                w.WriteBid(e.BidSub);
            }
            return buffer;
        }
    }
}
