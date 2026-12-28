using System;
using System.IO;
using System.Linq;
using System.Collections;
using System.Collections.Generic;

namespace ArrayToExcel;

public static partial class Extensions
{
    public static SchemaBuilder<T> AddSheet<T, TArray>(this SchemaBuilder<T> builder, TArray[,] array, Action<SchemaBuilder<IReadOnlyList<TArray>>>? schema = null)
    {
        if(array == null) throw new ArgumentNullException(nameof(array));
        
        return builder.AddSheet(array.AsEnumerableRows(), ArraySchema(array, schema));
    }

    public static void ToExcel<T>(this T[,] array, Stream stream, Action<SchemaBuilder<IReadOnlyList<T>>>? schema = null)
    {
        if(array == null) throw new ArgumentNullException(nameof(array));
        
        ExcelBuilder.Build(stream, array.AsEnumerableRows(), ArraySchema(array, schema));
    }

    private static Action<SchemaBuilder<IReadOnlyList<T>>> ArraySchema<T>(T[,] array, Action<SchemaBuilder<IReadOnlyList<T>>>? schema)
    {
        return builder =>
        {
            foreach(var col in Enumerable.Range(0, array.GetLength(1)))
                builder.AddColumn($"Column {col+1}", x => x[col]);
            
            builder.DefaultCols = true;
            schema?.Invoke(builder);
        };
    }

    public static byte[] ToExcel<T>(this T[,] array, Action<SchemaBuilder<IReadOnlyList<T>>>? schema = null)
    {
        using var ms = ToExcelStream(array, schema);
        return ms.ToArray();
    }

    public static MemoryStream ToExcelStream<T>(this T[,] array, Action<SchemaBuilder<IReadOnlyList<T>>>? schema = null)
    {
        return ExcelBuilder.BuildStream(ms => ToExcel(array, ms, schema));
    }

    private static IEnumerable<IReadOnlyList<T>> AsEnumerableRows<T>(this T[,] items)
    {
        var rows = items.GetLength(0);
        for (var r = 0; r < rows; r++)
            yield return new RowView<T>(items, r);
    }

    private readonly struct RowView<T>(T[,] items, int row) : IReadOnlyList<T>
    {
        public int Count => items.GetLength(1);

        public T this[int index] => items[row, index];

        IEnumerator IEnumerable.GetEnumerator() => GetEnumerator();

        public IEnumerator<T> GetEnumerator()
        {
            for(var col=0; col<Count; col++)
                yield return items[row, col];
        }
    }
}
