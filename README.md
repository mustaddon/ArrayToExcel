# ArrayToExcel

[![NuGet](https://img.shields.io/nuget/v/ArrayToExcel.svg)](https://www.nuget.org/packages/ArrayToExcel)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://github.com/mustaddon/ArrayToExcel/blob/master/LICENSE)
[![dependencies](https://img.shields.io/badge/dependencies-none-brightgreen.svg)](#)

Lightweight, zero-dependency .NET library for exporting arrays, collections and dictionaries to `.xlsx` workbooks.

## Features

- Export collections, lists, arrays (including 2D arrays), dictionaries, `DataTable`, and `DataSet`
- Write `.xlsx` output to a `byte[]` or directly to a `Stream`
- Stream worksheet rows incrementally to avoid buffering the entire sheet in memory
- Create multiple worksheets with custom sheet names
- Rename, sort, filter, resize, or remap columns
- Add custom columns, hyperlinks, percentages, dates, formulas, and wrapped text
- Generate formatted headers and Excel auto-filters out of the box
- Zero external dependencies

## Installation

```bash
dotnet add package ArrayToExcel
```

## Quick Start

### 1. Export with default settings

```csharp
using ArrayToExcel;

var items = Enumerable.Range(1, 10).Select(x => new
{
    Prop1 = $"Text #{x}",
    Prop2 = x * 1000,
    Prop3 = new DateOnly(2021, 11, 6).AddDays(-x),
});

byte[] excel = items.ToExcel();
```

![Example 1 output](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example1.png)

[Download example1.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example1.xlsx)

### Stream directly to a file or output stream

```csharp
using var stream = File.Create("export.xlsx");
items.ToExcel(stream);
```

> [!NOTE]
> Rows are written incrementally to the stream rather than buffering the entire worksheet in memory.

## Examples

### 2. Rename sheets and columns

```csharp
items.ToExcel(stream, schema => schema
    .SheetName("Example name")
    .ColumnName(m => m.Name.Replace("Prop", "Column #")));
```

![Example 2 output](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example2.png)

[Download example2.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example2.xlsx)

### 3. Sort columns

```csharp
items.ToExcel(stream, schema => schema
    .SortColumns(m => m.Name, desc: true));
```

![Example 3 output](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example3.png)

[Download example3.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example3.xlsx)

### 4. Map custom columns and hyperlinks

```csharp
items.ToExcel(stream, schema => schema
    .ClearColumns()
    .AddColumn("MyColumnName#1", x => new CellHyperlink($"https://www.google.com/search?q={x.Prop1}", x.Prop1))
    .AddColumn("MyColumnName#2", x => $"test:{x.Prop2}")
    .AddColumn("MyColumnName#3", x => x.Prop3));
```

![Example 4 output](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example4.png)

[Download example4.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example4.xlsx)

### 5. Add multiple sheets

```csharp
var extraItems = Enumerable.Range(1, 10).Select(x => new
{
    ExtraListProp1 = x,
    ExtraListProp2 = x * 10,
    ExtraListProp3 = x * 100,
    ExtraListProp4 = x * 1000,
});

items.ToExcel(stream, schema => schema
    .SheetName("Main")
    .AddSheet(extraItems));
```

![Example 5 output](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example5.png)

[Download example5.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example5.xlsx)

### 6. Export a `DataSet`

```csharp
var dataSet = new DataSet();

for (var i = 1; i <= 3; i++)
{
    var table = new DataTable($"Table{i}");
    dataSet.Tables.Add(table);

    table.Columns.Add($"Column {i}-1", typeof(string));
    table.Columns.Add($"Column {i}-2", typeof(int));
    table.Columns.Add($"Column {i}-3", typeof(DateTime));

    for (var x = 1; x <= 10 * i; x++)
        table.Rows.Add($"Text #{x}", x * 1000, DateTime.Now.AddDays(-x));
}

dataSet.ToExcel(stream);
```

![Example 6 output](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example6.png)

[Download example6.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example6.xlsx)

### 7. Export a two-dimensional array with formulas

```csharp
var matrix = new int[,]
{
    { 01, 02, 03 },
    { 11, 12, 13 },
    { 21, 22, 23 },
};

matrix.ToExcel(stream, schema => schema
    .AddColumn("Sum", x => new CellFormula((row, col) => $"A{row}+B{row}+C{row}")));
```

![Example 7 output](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example7.png)

[Download example7.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example7.xlsx)

## Example Application

See the runnable console project in [ExampleApp/Program.cs](https://github.com/mustaddon/ArrayToExcel/tree/master/Examples/Example.ConsoleApp/Program.cs).

## License

Released under the [MIT License](https://github.com/mustaddon/ArrayToExcel/blob/master/LICENSE).
