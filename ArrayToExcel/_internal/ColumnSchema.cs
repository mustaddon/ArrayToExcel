using System;
using System.Reflection;

namespace ArrayToExcel._internal;

internal class ColumnSchema
{
    public MemberInfo? Member;
    public uint Width = DefaultWidth;
    public string Name = string.Empty;
    public Func<object, object?>? Value;
    public int Index;

    public const uint DefaultWidth = 20;

    public static readonly Func<object, object?> DefaultValue = x => x;
}

