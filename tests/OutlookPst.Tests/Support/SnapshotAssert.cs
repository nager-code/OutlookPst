namespace OutlookPst.Tests.Support;

/// <summary>Compares two views of a store message by message, and says where they differ.</summary>
internal static class SnapshotAssert
{
    public static void Equal(
        IReadOnlyDictionary<string, List<MessageSnapshot>> expected,
        IReadOnlyDictionary<string, List<MessageSnapshot>> actual)
    {
        Assert.Equal(expected.Keys.Order(StringComparer.Ordinal), actual.Keys.Order(StringComparer.Ordinal));
        foreach (var (path, messages) in expected)
        {
            var read = actual[path];
            Assert.True(messages.Count == read.Count, $"{path}: {messages.Count} messages expected, {read.Count} read.");
            for (int i = 0; i < messages.Count; i++)
                Equal(messages[i], read[i], $"{path}[{i}]");
        }
    }

    /// <summary>The bodies are compared only where <paramref name="actual"/> has one: plain-text mails.</summary>
    public static void Equal(MessageSnapshot expected, MessageSnapshot actual, string where)
    {
        Same(expected.Subject, actual.Subject, where, "subject");
        Same(expected.From, actual.From, where, "sender");
        Same(expected.To, actual.To, where, "To");
        Same(expected.Cc, actual.Cc, where, "Cc");
        Assert.True(expected.IsRead == actual.IsRead, $"{where}: read state {expected.IsRead} expected, {actual.IsRead} read.");
        if (actual.Body != null)
            Same(expected.Body, actual.Body, where, "body");

        Assert.True(expected.Attachments.Count == actual.Attachments.Count,
            $"{where}: {expected.Attachments.Count} attachments expected, {actual.Attachments.Count} read.");
        for (int i = 0; i < expected.Attachments.Count; i++)
        {
            var e = expected.Attachments[i];
            var a = actual.Attachments[i];
            string at = $"{where} attachment {i}";
            Same(e.FileName, a.FileName, at, "name");
            Assert.True(e.Content.AsSpan().SequenceEqual(a.Content),
                $"{at}: {e.Content.Length} bytes expected, {a.Content.Length} read, or other bytes.");
            Assert.True((e.Embedded == null) == (a.Embedded == null), $"{at}: embedded message expected: {e.Embedded != null}.");
            if (e.Embedded != null)
                Equal(e.Embedded, a.Embedded!, at);
        }
    }

    private static void Same(string? expected, string? actual, string where, string what)
    {
        if (!string.Equals(expected, actual, StringComparison.Ordinal))
            Assert.Fail($"{where}: {what} differs.\nExpected: {Show(expected)}\nRead:     {Show(actual)}");
    }

    private static string Show(string? value) =>
        value == null ? "(null)" : value.Length > 300 ? $"\"{value[..300]}…\" ({value.Length} chars)" : $"\"{value}\"";
}
