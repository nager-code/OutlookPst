using System;
using System.Collections.Generic;
using System.IO;
using System.Text;

namespace PstBuilder.Messaging
{
    /// <summary>
    /// In plain words: a scratch pad on disk for the lines of the folder listings, so a mailbox with a
    /// million messages does not keep a million lines in memory until the file is finished.
    /// Holds contents-table rows in a temporary file that is deleted when the spool is closed. Rows are
    /// written in runs; a run is read back in one go when its folder's contents table is built.
    /// </summary>
    internal sealed class RowSpool : IDisposable
    {
        private readonly FileStream _file;
        private readonly BinaryWriter _writer;

        public RowSpool()
        {
            string path = Path.Combine(Path.GetTempPath(), "pstbuilder-rows-" + Guid.NewGuid().ToString("N") + ".tmp");
            _file = new FileStream(path, FileMode.CreateNew, FileAccess.ReadWrite, FileShare.None, 1 << 16, FileOptions.DeleteOnClose);
            _writer = new BinaryWriter(_file, Encoding.UTF8, leaveOpen: true);
        }

        /// <summary>Writes a run of rows at the end of the spool and returns where it starts.</summary>
        public long Append(List<ContentsRow> rows)
        {
            _file.Seek(0, SeekOrigin.End);
            long offset = _file.Position;
            foreach (var row in rows)
            {
                _writer.Write(row.RowId);
                _writer.Write(row.MessageClass ?? string.Empty);
                _writer.Write(row.Subject ?? string.Empty);
                _writer.Write(row.Sender ?? string.Empty);
                _writer.Write(row.DisplayTo ?? string.Empty);
                _writer.Write(row.DisplayCc ?? string.Empty);
                _writer.Write(row.ConversationTopic ?? string.Empty);
                _writer.Write(row.ConversationIndex?.Length ?? -1);
                if (row.ConversationIndex != null) _writer.Write(row.ConversationIndex);
                _writer.Write(row.Flags);
                _writer.Write(row.Importance);
                _writer.Write(row.Sensitivity);
                _writer.Write(row.DeliveryFileTime);
                _writer.Write(row.SubmitFileTime);
                _writer.Write(row.LastModFileTime);
                _writer.Write(row.Size);
            }
            _writer.Flush();
            return offset;
        }

        /// <summary>Reads back a run of <paramref name="count"/> rows starting at <paramref name="offset"/>.</summary>
        public IEnumerable<ContentsRow> Read(long offset, int count)
        {
            _file.Seek(offset, SeekOrigin.Begin);
            using var reader = new BinaryReader(_file, Encoding.UTF8, leaveOpen: true);
            for (int i = 0; i < count; i++)
            {
                var row = new ContentsRow
                {
                    RowId = reader.ReadUInt32(),
                    MessageClass = reader.ReadString(),
                    Subject = reader.ReadString(),
                    Sender = reader.ReadString(),
                    DisplayTo = reader.ReadString(),
                    DisplayCc = reader.ReadString(),
                    ConversationTopic = reader.ReadString(),
                };
                int indexLength = reader.ReadInt32();
                if (indexLength >= 0) row.ConversationIndex = reader.ReadBytes(indexLength);
                row.Flags = reader.ReadInt32();
                row.Importance = reader.ReadInt32();
                row.Sensitivity = reader.ReadInt32();
                row.DeliveryFileTime = reader.ReadInt64();
                row.SubmitFileTime = reader.ReadInt64();
                row.LastModFileTime = reader.ReadInt64();
                row.Size = reader.ReadInt32();
                yield return row;
            }
        }

        public void Dispose()
        {
            _writer.Dispose();
            _file.Dispose(); // the file is deleted on close
        }
    }
}
