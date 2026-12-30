using System;

namespace OutlookPst.Messaging;

/// <summary>
/// Well-known MAPI property-set GUIDs ([MS-OXPROPS] 1.3.2) used by named properties on contacts,
/// appointments, tasks, and notes.
/// </summary>
public static class PropertySets
{
    /// <summary>PS_MAPI.</summary>
    public static readonly Guid Mapi = new("00020328-0000-0000-C000-000000000046");
    /// <summary>PS_PUBLIC_STRINGS.</summary>
    public static readonly Guid PublicStrings = new("00020329-0000-0000-C000-000000000046");
    /// <summary>PSETID_Common.</summary>
    public static readonly Guid Common = new("00062008-0000-0000-C000-000000000046");
    /// <summary>PSETID_Address (contacts).</summary>
    public static readonly Guid Address = new("00062004-0000-0000-C000-000000000046");
    /// <summary>PSETID_Appointment (calendar).</summary>
    public static readonly Guid Appointment = new("00062002-0000-0000-C000-000000000046");
    /// <summary>PSETID_Meeting (meeting requests and their answers).</summary>
    public static readonly Guid Meeting = new("6ED8DA90-450B-101B-98DA-00AA003F1305");
    /// <summary>PSETID_Task (tasks).</summary>
    public static readonly Guid Task = new("00062003-0000-0000-C000-000000000046");
    /// <summary>PSETID_Note (sticky notes).</summary>
    public static readonly Guid Note = new("0006200E-0000-0000-C000-000000000046");
}
