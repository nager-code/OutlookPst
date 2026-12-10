using System;
using System.Text;
using System.Threading;
using OutlookPst.Ltp;

namespace OutlookPst.Messaging;

/// <summary>
/// Reads the values of the messaging objects. A value of a type other than the one the property has by its
/// definition counts as missing: writers differ, and a wrong type is no reason to fail a whole message.
/// </summary>
internal static class ValueReader
{
    public static string? String(PropertyValue? value, Encoding? encoding) =>
        value != null && value.Type is PropertyType.String or PropertyType.String8 ? value.GetString(encoding) : null;

    public static string[]? Strings(PropertyValue? value, Encoding? encoding) => value?.Type switch
    {
        PropertyType.MultipleString or PropertyType.MultipleString8 => value.GetStringArray(encoding),
        PropertyType.String or PropertyType.String8 => new[] { value.GetString(encoding) },
        _ => null,
    };

    public static int? Int32(PropertyValue? value) => value?.Type switch
    {
        PropertyType.Integer32 => value.GetInt32(),
        PropertyType.Integer16 => value.GetInt16(),
        _ => null,
    };

    public static long? Int64(PropertyValue? value) => value?.Type switch
    {
        PropertyType.Integer64 => value.GetInt64(),
        PropertyType.Integer32 => value.GetInt32(),
        PropertyType.Integer16 => value.GetInt16(),
        _ => null,
    };

    public static bool? Boolean(PropertyValue? value) => value?.Type switch
    {
        PropertyType.Boolean => value.GetBoolean(),
        PropertyType.Integer32 => value.GetInt32() != 0,
        PropertyType.Integer16 => value.GetInt16() != 0,
        _ => null,
    };

    // A time that is no time (a number outside what a DateTime holds, a value of the wrong size) counts as missing too:
    // other writers and damage leave such values, and a date is no reason to fail a message or the list of a folder.
    public static DateTime? Time(PropertyValue? value) =>
        value != null && value.Type is PropertyType.Time ? value.TryGetDateTime() : null;

    public static byte[]? Binary(PropertyValue? value) =>
        value != null && value.Type is PropertyType.Binary ? value.GetBinary() : null;

    /// <summary>The value, made once: when two threads ask at the same time, both make it and one is kept.</summary>
    public static T Once<T, TState>(ref T? field, TState state, Func<TState, T> create)
        where T : class
    {
        var value = Volatile.Read(ref field);
        if (value != null) return value;
        value = create(state);
        return Interlocked.CompareExchange(ref field, value, null) ?? value;
    }
}
