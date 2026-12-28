using System;
using System.Data;
using System.IO;
using System.Linq;

namespace ArrayToExcel;

public static partial class Extensions
{
    public static void ToExcel(this DataSet dataSet, Stream stream, Action<DataTable, SchemaBuilder<DataRow>>? schema = null)
    {
        if(dataSet == null) throw new ArgumentNullException(nameof(dataSet));

        var tables = dataSet.Tables.AsEnumerable().ToList();

        if (tables.Count == 0)
        {
            ExcelBuilder.Build(stream, Array.Empty<object>());
            return;
        }

        ToExcel(tables.First(), stream, builder =>
        {
            foreach (var table in tables.Skip(1))
                builder.AddSheet(table, s => schema?.Invoke(table, s));

            schema?.Invoke(tables.First(), builder);
        });
    }

    public static byte[] ToExcel(this DataSet dataSet, Action<DataTable, SchemaBuilder<DataRow>>? schema = null)
    {
        using var ms = ToExcelStream(dataSet, schema);
        return ms.ToArray();
    }

    public static MemoryStream ToExcelStream(this DataSet dataSet, Action<DataTable, SchemaBuilder<DataRow>>? schema = null)
    {
        return ExcelBuilder.BuildStream(ms => ToExcel(dataSet, ms, schema));
    }
}
