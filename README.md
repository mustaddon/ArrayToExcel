# ArrayToExcel

[![NuGet](https://img.shields.io/nuget/v/ArrayToExcel.svg)](https://www.nuget.org/packages/ArrayToExcel)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](https://github.com/mustaddon/ArrayToExcel/blob/master/LICENSE)
[![dependencies](https://img.shields.io/badge/dependencies-none-brightgreen.svg)](#)

Lightweight .NET library for exporting arrays, collections, lists to XLSX workbooks.

## Features

- Export collections, lists, arrays, dictionaries, `DataTable`, and `DataSet`
- Write XLSX files to a byte array or directly to a stream
- Stream worksheet rows incrementally to reduce memory usage
- Add multiple worksheets and configure sheet names
- Rename, sort, filter, resize, or map columns
- Add custom columns and formulas
- Support text wrapping, hyperlinks, dates, percentages, and formula cells
- Generate Excel auto-filters and formatted headers
- Zero dependencies



## Example 1: Create with default settings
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
Result:
[example1.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example1.xlsx)

![](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example1.png)


### Write directly to a stream
```csharp
using var stream = File.Create("export.xlsx");
items.ToExcel(stream);
```
> [!NOTE]
> Rows are written incrementally to the stream, avoiding buffering the entire worksheet in memory.


## Example 2: Rename sheet and columns
```csharp
items.ToExcel(stream, schema => schema
    .SheetName("Example name")
    .ColumnName(m => m.Name.Replace("Prop", "Column #")));
```
Result:
[example2.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example2.xlsx)

![](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example2.png)


## Example 3: Sort columns
```csharp
items.ToExcel(stream, schema => schema
    .SortColumns(m => m.Name, desc: true));
```
Result:
[example3.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example3.xlsx)

![](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example3.png)


## Example 4: Custom column's mapping
```csharp
items.ToExcel(stream, schema => schema
    .ClearColumns()
    .AddColumn("MyColumnName#1", x => new CellHyperlink($"https://www.google.com/search?q={x.Prop1}", x.Prop1))
    .AddColumn("MyColumnName#2", x => $"test:{x.Prop2}")
    .AddColumn("MyColumnName#3", x => x.Prop3));
```
Result:
[example4.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example4.xlsx)

![](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example4.png)


## Example 5: Additional sheets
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
Result:
[example5.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example5.xlsx)

![](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example5.png)


## Example 6: Create from DataSet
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
Result:
[example6.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example6.xlsx)

![](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example6.png)


## Example 7: Two-dimensional array
```csharp
var matrix = new int[,]
{
    { 01, 02, 03 },
    { 11, 12, 13 },
    { 21, 22, 23 },
};

matrix.ToExcel(stream, schema => schema
    .AddColumn("Sum", x => new CellFormula((row,col) => $"A{row}+B{row}+C{row}")));
```
Result:
[example7.xlsx](https://github.com/mustaddon/ArrayToExcel/raw/master/Examples/example7.xlsx)

![](https://raw.githubusercontent.com/mustaddon/ArrayToExcel/master/Examples/example7.png)

## Example application

A runnable console example is available at [ExampleApp/Program.cs](https://github.com/mustaddon/ArrayToExcel/tree/master/Examples/Example.ConsoleApp/Program.cs)
