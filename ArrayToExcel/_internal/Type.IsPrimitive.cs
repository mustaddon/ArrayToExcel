using System;
using System.Collections.Generic;

namespace ArrayToExcel._internal;

internal static partial class TypeExt
{
    internal static bool IsPrimitiveExt(this Type type)
    {
        var actual = Nullable.GetUnderlyingType(type) ?? type;
        return actual.IsEnum || _primeTypes.Contains(actual);
    }

    static readonly HashSet<Type> _primeTypes =
    [
        typeof(bool),
        typeof(string),
        typeof(char),
        typeof(byte),
        typeof(sbyte),
        typeof(short),
        typeof(ushort),
        typeof(int),
        typeof(uint),
        typeof(nint),
        typeof(nuint),
        typeof(long),
        typeof(ulong),
        typeof(float),
        typeof(double),
        typeof(decimal),
        typeof(System.Numerics.BigInteger),
        typeof(DateTime),
        typeof(DateTimeOffset),
        typeof(TimeSpan),
        typeof(Guid),
        typeof(Uri),
#if NET6_0_OR_GREATER
        typeof(DateOnly),
        typeof(TimeOnly),
        typeof(Half),
#endif
#if NET8_0_OR_GREATER
        typeof(Int128),
        typeof(UInt128),
#endif
    ];
}

