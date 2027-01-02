namespace ArrayToExcel;

public static partial class Extensions
{
    public static void ToExcel(this DataTable dataTable, Stream stream, Action<SchemaBuilder<DataRow>>? schema = null)
    { 
        if(dataTable == null) throw new ArgumentNullException(nameof(dataTable));

        ExcelBuilder.Build(stream, dataTable.Rows.AsEnumerable(), DataTableSchema(dataTable, schema));
    }

    public static byte[] ToExcel(this DataTable dataTable, Action<SchemaBuilder<DataRow>>? schema = null)
    {
        using var ms = ToExcelStream(dataTable, schema);
        return ms.ToArray();
    }

    public static MemoryStream ToExcelStream(this DataTable dataTable, Action<SchemaBuilder<DataRow>>? schema = null)
    {
        return ExcelBuilder.BuildStream(ms => ToExcel(dataTable, ms, schema));
    }

    public static SchemaBuilder<T> AddSheet<T>(this SchemaBuilder<T> builder, DataTable dataTable, Action<SchemaBuilder<DataRow>>? schema = null)
    {
        if(dataTable == null) throw new ArgumentNullException(nameof(dataTable));

        return builder.AddSheet(dataTable.Rows.AsEnumerable(), DataTableSchema(dataTable, schema));
    }

    private static Action<SchemaBuilder<DataRow>> DataTableSchema(DataTable dataTable, Action<SchemaBuilder<DataRow>>? schema)
    {
        return builder =>
        {
            if (!string.IsNullOrWhiteSpace(dataTable.TableName))
                builder.SheetName(dataTable.TableName);

            builder.ClearColumns();
            foreach (DataColumn col in dataTable.Columns)
                builder.AddColumn(col.ColumnName, x => x[col]);

            schema?.Invoke(builder);
        };
    }

    private static IEnumerable<DataRow> AsEnumerable(this DataRowCollection items)
    {
        foreach (DataRow item in items)
            yield return item;
    }

    private static IEnumerable<DataTable> AsEnumerable(this DataTableCollection items)
    {
        foreach (DataTable item in items)
            yield return item;
    }
}
