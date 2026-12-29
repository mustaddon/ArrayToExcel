using System.Reflection;
using ArrayToExcel._internal;

namespace ArrayToExcel;

public sealed class ColumnInfo
{
    internal ColumnInfo(ColumnSchema schema)
    {
        Schema = schema;
    }

    internal ColumnSchema Schema { get; }

    public int Index { get => this.Schema.Index; }
    public string Name { get => this.Schema.Name; }
    public MemberInfo? Member { get => this.Schema.Member; }
}
