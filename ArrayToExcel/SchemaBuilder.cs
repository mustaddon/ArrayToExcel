using System;
using System.Collections;
using System.Collections.Generic;
using System.Linq;
using System.Reflection;
using ArrayToExcel._internal;

namespace ArrayToExcel
{
    public sealed class SchemaBuilder<T>
    {
        internal SchemaBuilder(IEnumerable items, List<SheetSchema>? parentChilds = null)
        {
            Childs = parentChilds ?? [];
            Schema = new($"Sheet{(parentChilds?.Count + 2) ?? 1}", DefaultColumns(items), items);
            Reindex();
        }

        private bool DefaultCols = true;

        internal SheetSchema Schema { get; }
        internal List<SheetSchema> Childs { get; }

        public SchemaBuilder<T> SheetName(string name)
        {
            Schema.SheetName = name;
            return this;
        }

        public SchemaBuilder<T> WrapText(bool value)
        {
            Schema.WrapText = value;
            return this;
        }

        public SchemaBuilder<T> DateOnly(bool value)
        {
            Schema.DateOnly = value;
            return this;
        }
        
        public SchemaBuilder<T> ColumnValue(Func<ColumnInfo, T, object?> value)
        {
            DefaultCols = false;
            foreach (var col in Schema.Columns.Select(x => new ColumnInfo(x)))
                col.Schema.Value = x => value(col, (T)x);
            return this;
        }

        public SchemaBuilder<T> ColumnName(Func<ColumnInfo, string> name)
        {
            DefaultCols = false;
            foreach (var col in Schema.Columns.Select(x => new ColumnInfo(x)))
                col.Schema.Name = name(col);
            return this;
        }

        public SchemaBuilder<T> ColumnWidth(Func<ColumnInfo, uint> width)
        {
            DefaultCols = false;
            foreach (var col in Schema.Columns.Select(x => new ColumnInfo(x)))
                col.Schema.Width = width(col);
            return this;
        }

        [Obsolete("Method is deprecated, please use RemoveColumns instead.")]
        public SchemaBuilder<T> ColumnFilter(Func<ColumnInfo, bool> filter)
            => RemoveColumns(x => !filter(x));

        public SchemaBuilder<T> RemoveColumns(Func<ColumnInfo, bool> predicate)
        {
            DefaultCols = false;
            Schema.Columns = [.. Schema.Columns
                .Select(x => new ColumnInfo(x))
                .Where(x => !predicate(x))
                .Select(x => x.Schema)];
            Reindex();
            return this;
        }

        [Obsolete("Method is deprecated, please use SortColumns instead.")]
        public SchemaBuilder<T> ColumnSort<TKey>(Func<ColumnInfo, TKey> sort, bool desc = false)
            => SortColumns(sort, desc);

        public SchemaBuilder<T> SortColumns<TKey>(Func<ColumnInfo, TKey> sort, bool desc = false)
        {
            DefaultCols = false;
            var colInfos = Schema.Columns.Select(x => new ColumnInfo(x)).ToList();

            Schema.Columns = [.. (desc
                ? colInfos.OrderByDescending(sort)
                : colInfos.OrderBy(sort)
            ).Select(x => x.Schema)];

            Reindex();
            return this;
        }

        public SchemaBuilder<T> ClearColumns()
        {
            Schema.Columns.Clear();
            DefaultCols = false;
            return this;
        }

        public SchemaBuilder<T> KeepDefaultColumns()
        {
            DefaultCols = false;
            return this;
        }

        public SchemaBuilder<T> AddColumn(string name, Func<T, object?> value, uint width = ColumnSchema.DefaultWidth)
        {
            if (DefaultCols)
            {
                Schema.Columns.Clear();
                DefaultCols = false;
            }

            Schema.Columns.Add(new()
            {
                Name = name,
                Value = x => value((T)x),
                Width = width,
                Index = Schema.Columns.Count,
            });

            return this;
        }

        void Reindex()
        {
            for (var i = 0; i < Schema.Columns.Count; i++)
                Schema.Columns[i].Index = i;
        }

        public SchemaBuilder<T> AddSheet<TList>(IEnumerable<TList> list, Action<SchemaBuilder<TList>>? schema = null)
        {
            var builder = new SchemaBuilder<TList>(list, Childs);
            schema?.Invoke(builder);
            Childs.Add(builder.Schema);
            return this;
        }

        private static List<ColumnSchema> DefaultColumns(IEnumerable items)
        {
            var type = items.GetType().GetElementTypeExt() ?? typeof(T);
            List<ColumnSchema> result;

            if (type == typeof(object))
            {
                var enumerator = items.GetEnumerator();

                if (!enumerator.MoveNext())
                    return [];

                type = enumerator.Current.GetType();
            }

            if (typeof(IDictionary<string, object?>).IsAssignableFrom(type))
            {
                var enumerator = items.GetEnumerator();
                enumerator.MoveNext();
                return (enumerator.Current as IDictionary<string, object?>)
                    ?.Select(kvp => new ColumnSchema()
                    {
                        Name = kvp.Key,
                        Value = new(x => (x as IDictionary<string, object?>)?.TryGetValue(kvp.Key, out var val) == true ? val : null),
                    })
                    .ToList() ?? [];
            }

            result = [];

            if (typeof(IDictionary).IsAssignableFrom(type))
            {
                var enumerator = items.GetEnumerator();
                enumerator.MoveNext();
                var dict = (enumerator.Current as IDictionary)?.GetEnumerator();

                if(dict != null)
                    while (dict.MoveNext() == true)
                    {
                        var key = dict.Key;

                        if (key == null)
                            continue;

                        result.Add(new()
                        {
                            Name = key.ToString()!,
                            Value = new(x => (x as IDictionary)?[key]),
                        });
                    }

                return result;
            }

            if (type is not ICellValue && !type.IsPrimitiveExt())
                result = [.. type.GetMembers(BindingFlags.Instance | BindingFlags.Public)
                    .Where(x => (x is PropertyInfo prop && prop.CanRead) || x is FieldInfo)
                    .Select(member => new ColumnSchema
                    {
                        Member = member,
                        Name = member.Name,
                        Value = new(x => (member as PropertyInfo)?.GetValue(x) ?? (member as FieldInfo)?.GetValue(x)),
                    })];

            if (result.Count == 0)
                result.Add(new()
                {
                    Name = "Value",
                    Value = ColumnSchema.DefaultValue,
                });

            return result;
        }

    }
}
