using System;
using System.Collections.Generic;
using System.Linq;

namespace OutlookPst.Pim;

/// <summary>A component of an iCalendar file: its properties and the components inside it.</summary>
internal sealed class IcalComponent
{
    public string Name { get; private init; } = string.Empty;

    public List<ContentLine> Lines { get; } = [];

    public List<IcalComponent> Children { get; } = [];

    /// <summary>In vCalendar 1.0, as in vCard 2.1, a backslash is no escape: "C:\new" is what it says.</summary>
    public bool Legacy { get; private set; }

    /// <summary>The zone of the calendar the items go into, for dates and times that name none; null is UTC.</summary>
    public TimeZoneInfo? Home { get; private set; }

    public ContentLine? First(string name) => Lines.FirstOrDefault(l => l.Name == name);

    public string? Value(string name) => First(name)?.Text(Legacy);

    /// <summary>Whether the value of the property is this keyword, in whatever case.</summary>
    public bool Is(string name, string keyword) => string.Equals(Value(name)?.Trim(), keyword, StringComparison.OrdinalIgnoreCase);

    public void Configure(bool legacy, TimeZoneInfo? home)
    {
        Legacy = legacy;
        Home = home;
        foreach (var child in Children) child.Configure(legacy, home);
    }

    // The lines of a component that are read, by name: of these the first is read, ...
    private static readonly HashSet<string> FirstLines = new(StringComparer.Ordinal)
    {
        "VERSION", "METHOD", "UID", "RECURRENCE-ID", "DTSTART", "DTEND", "DURATION", "DUE", "COMPLETED", "SUMMARY", "LOCATION",
        "DESCRIPTION", "RRULE", "ORGANIZER", "TRIGGER", "ACTION", "CLASS", "PRIORITY", "STATUS", "PERCENT-COMPLETE", "TRANSP",
        "X-MICROSOFT-CDO-BUSYSTATUS", "SEQUENCE",
    };

    // The alarms of an event or task that are read; Outlook has one reminder, and a calendar a few alarms at most.
    private const int MaxAlarms = 16;

    // ... and of these every one.
    private static readonly HashSet<string> EveryLine = new(StringComparer.Ordinal) { "ATTENDEE", "EXDATE", "CATEGORIES" };

    /// <summary>
    /// Reads the components that are mapped, with the lines of them that are read: the first calendar, its events,
    /// its first task, and the first alarms of each (MaxAlarms). Everything else is passed over as it is read, so
    /// that a file of millions of lines that are not read takes no more memory than its text.
    /// </summary>
    /// <returns>A component without a name, which holds those at the top of the file.</returns>
    public static IcalComponent Read(IEnumerable<ContentLine> lines)
    {
        var root = new IcalComponent();
        var stack = new Stack<IcalComponent>();
        stack.Push(root);
        // The components open in one that is passed over, that one counted: a count, not a stack, so that
        // components nested a million deep take no memory either.
        int ignored = 0;
        foreach (var line in lines)
        {
            var current = stack.Peek();
            if (line.Name == "BEGIN")
            {
                if (ignored > 0) { ignored++; continue; }
                string name = line.Value.Trim().ToUpperInvariant();
                if (!IsMapped(current, name)) { ignored++; continue; }
                var child = new IcalComponent { Name = name };
                current.Children.Add(child);
                stack.Push(child);
            }
            else if (line.Name == "END")
            {
                if (ignored > 0) ignored--;
                else if (stack.Count > 1) stack.Pop();
            }
            else if (ignored == 0 && IsRead(current, line))
            {
                current.Lines.Add(line);
            }
        }
        return root;
    }

    private static bool IsMapped(IcalComponent parent, string name)
    {
        bool top = parent.Name.Length == 0 || parent.Name == "VCALENDAR";
        return name switch
        {
            "VCALENDAR" => parent.Name.Length == 0 && !parent.Children.Any(c => c.Name == "VCALENDAR"),
            // The events are all read: the changed occurrences of the first follow it, with its UID.
            "VEVENT" => top,
            "VTODO" => top && !parent.Children.Any(c => c.Name == "VTODO"),
            // Of the alarms the first that reminds before the start is taken (see AppointmentReader), so a few are read.
            "VALARM" => (parent.Name == "VEVENT" || parent.Name == "VTODO") && parent.Children.Count(c => c.Name == "VALARM") < MaxAlarms,
            _ => false,
        };
    }

    private static bool IsRead(IcalComponent component, ContentLine line)
    {
        if (EveryLine.Contains(line.Name)) return true;
        // Of the alternative descriptions, the first in HTML.
        if (line.Name == "X-ALT-DESC")
            return string.Equals(line.Param("FMTTYPE"), "text/html", StringComparison.OrdinalIgnoreCase)
                && component.First("X-ALT-DESC") == null;
        return FirstLines.Contains(line.Name) && component.First(line.Name) == null;
    }
}
