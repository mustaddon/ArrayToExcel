using ArrayToExcel;
using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Dynamic;
using System.IO;
using System.Linq;

namespace ConsoleApp;

class Program
{
    static void Main()
    {
        Environment.CurrentDirectory = AppContext.BaseDirectory;

        Example1();
        Example2();
        Example3();
        Example4();
        Example5();
        Example6();
        Example7();

        TestTypes();
        TestDictionary();
        TestExpandoObject();
        TestHashtable();
        TestDataTable();
        Test2DimArray();
        TestObject();
    }


    // different types + stream
    static void TestTypes()
    {
        var items = Enumerable.Range(1, 100).Select(x => new
        {
            String = "a: text text text, \nb: text text text !!! ",
            WrapText = new CellText("1) text text text; \n2) text text text", wrapText: true),
            Uri = new Uri($"https://www.google.com/search?q={x}"),
            Hyperlink = new CellHyperlink($"https://www.google.com/search?q={x}", $"link_{x}"),
            Formula = new CellFormula(row => $"L{row}+P{row}"),
            Percent = new CellPercent(1d / x),
            DateOnly = DateOnly.FromDateTime(DateTime.Today.AddDays(-x)),
            DateTime = DateTime.Now.AddDays(-x),
            DateTimeOffset = DateTimeOffset.Now.AddDays(-x),
            Bool = x % 2 == 0,
            NullableBool = x % 2 == 0 ? (bool?)true : null,
            Int = -x * 100,
            Uint = (uint)x * 100,
            Long = (long)x * 100,
            Double = x == 1 ? double.NaN : (x == 2 ? double.PositiveInfinity :  (x == 3 ? double.NegativeInfinity :  1.1d + x)),
            Float = 1.1f + x,
            Decimal = 1.1m + x,
        });

        using var file = File.Create($@"..\{nameof(TestTypes)}.xlsx");

        items.ToExcel(file, schema => schema.SheetName("All Types")
            // Additional sheets
            .AddSheet(items.Select(x => x.String), s => s.SheetName("Strings"))
            .AddSheet(items.Select(x => x.Uri), s => s.SheetName("Uris"))
            .AddSheet(items.Select(x => x.Hyperlink), s => s.SheetName("Hyperlinks"))
            .AddSheet(items.Select(x => x.Percent), s => s.SheetName("Percents"))
            .AddSheet(items.Select(x => x.DateOnly), s => s.SheetName("DateOnlys"))
            .AddSheet(items.Select(x => x.DateTime), s => s.SheetName("DateTimes"))
            .AddSheet(items.Select(x => x.Bool), s => s.SheetName("Bools"))
            .AddSheet(items.Select(x => x.NullableBool), s => s.SheetName("NullableBools"))
            .AddSheet(items.Select(x => x.Int), s => s.SheetName("Ints"))
            .AddSheet(items.Select(x => x.Double), s => s.SheetName("Doubles")));
    }

    static readonly IEnumerable<SomeItem> SomeItems = Enumerable.Range(1, 10).Select(x => new SomeItem
    {
        Prop1 = $"Text #{x}",
        Prop2 = x * 1000,
        Prop3 = new DateOnly(2021, 11, 6).AddDays(-x),
    });

    // default settings
    static void Example1()
    {
        byte[] excel = SomeItems.ToExcel();

        File.WriteAllBytes($@"..\..\..\..\{nameof(Example1)}.xlsx".ToLower(), excel);
    }

    // rename sheet and columns
    static void Example2()
    {
        using var stream = File.Create($@"..\..\..\..\{nameof(Example2)}.xlsx".ToLower());

        SomeItems.ToExcel(stream, schema => schema
            .SheetName("Example name")
            .ColumnName(m => m.Name.Replace("Prop", "Column #")));
    }

    // sort columns
    static void Example3()
    {
        using var stream = File.Create($@"..\..\..\..\{nameof(Example3)}.xlsx".ToLower());
        
        SomeItems.ToExcel(stream, schema => schema
            .SortColumns(m => m.Name, desc: true));
    }

    // custom column's mapping
    static void Example4()
    {
        using var stream = File.Create($@"..\..\..\..\{nameof(Example4)}.xlsx".ToLower());
        
        SomeItems.ToExcel(stream, schema => schema
            .ClearColumns()
            .AddColumn("MyColumnName#1", x => new CellHyperlink($"https://www.google.com/search?q={x.Prop1}", x.Prop1))
            .AddColumn("MyColumnName#2", x => $"test:{x.Prop2}")
            .AddColumn("MyColumnName#3", x => x.Prop3));
    }

    // additional sheets
    static void Example5()
    {
        var extraItems = Enumerable.Range(1, 10).Select(x => new
        {
            ExtraListProp1 = x,
            ExtraListProp2 = x * 10,
            ExtraListProp3 = x * 100,
            ExtraListProp4 = x * 1000,
        });
        
        using var stream = File.Create($@"..\..\..\..\{nameof(Example5)}.xlsx".ToLower());
        
        SomeItems.ToExcel(stream, schema => schema
            .SheetName("Main")
            .AddSheet(extraItems));
    }

    // DataSet
    static void Example6()
    {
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

        using var stream = File.Create($@"..\..\..\..\{nameof(Example6)}.xlsx".ToLower());
        
        dataSet.ToExcel(stream);
    }

    // 2 dim array
    static void Example7()
    {
        var matrix = new int[,]
        {
            { 01, 02, 03 },
            { 11, 12, 13 },
            { 21, 22, 23 },
        };

        using var stream = File.Create($@"..\..\..\..\{nameof(Example7)}.xlsx".ToLower());
        
        matrix.ToExcel(stream, schema => schema
            .AddColumn("Sum", x => new CellFormula((row,col) => $"A{row}+B{row}+C{row}")));
    }

    // list of dictionaries 
    static void TestDictionary()
    {
        var items = Enumerable.Range(1, 100).Select(x => new Dictionary<object, object>
        {
            { "Column #1", $"Text #{x}" },
            { "Column #2", x * 1000 },
            { "Column #3", DateTime.Now.AddDays(-x) },
        });

        using var stream = File.Create($@"..\{nameof(TestDictionary)}.xlsx");
        
        items.ToExcel(stream, s => s
            .AddSheet(items.Skip(10))); // extra sheet
    }

    // list of expandos 
    static void TestExpandoObject()
    {
        var items = Enumerable.Range(1, 100).Select(x =>
        {
            var item = new ExpandoObject();
            var itemDict = item as IDictionary<string, object>;
            itemDict.Add("Column #1", $"Text #{x}");
            itemDict.Add("Column #2", x * 1000);
            itemDict.Add("Column #3", DateTime.Now.AddDays(-x));
            return item;
        });

        using var stream = File.Create($@"..\{nameof(TestExpandoObject)}.xlsx");
        
        items.ToExcel(stream, s => s
            .AddSheet(items.Skip(10))); // extra sheet
    }

    // list of hashtables
    static void TestHashtable()
    {
        var items = Enumerable.Range(1, 100).Select(x =>
        {
            var item = new Hashtable
            {
                { "Column #1", $"Text #{x}" },
                { "Column #2", x * 1000 },
                { "Column #3", DateTime.Now.AddDays(-x) }
            };
            return item;
        });

        using var stream = File.Create($@"..\{nameof(TestHashtable)}.xlsx");
        
        items.ToExcel(stream, s => s
            .AddSheet(items.Skip(10))); // extra sheet
    }

    // DataTable
    static void TestDataTable()
    {
        var table = new DataTable("Table1");

        table.Columns.Add("Column #1", typeof(string));
        table.Columns.Add("Column #2", typeof(int));
        table.Columns.Add("Column #3", typeof(DateTime));

        for (var x = 1; x <= 100; x++)
            table.Rows.Add($"Text #{x}", x * 1000, DateTime.Now.AddDays(-x));

        using var stream = File.Create($@"..\{nameof(TestDataTable)}.xlsx");
        
        table.ToExcel(stream, s => s
            .AddSheet(table, ss => ss.SheetName("Table2"))
            .AddSheet(SomeItems));
    }

    // 2 dim array
    static void Test2DimArray()
    {
        var items = new int[20, 5];
        for(var i=0; i<items.GetLength(0); i++)
            for(var j=0; j<items.GetLength(1); j++)
                items[i,j] = i*items.GetLength(1)+j;

        using var stream = File.Create($@"..\{nameof(Test2DimArray)}.xlsx");
        
        items.ToExcel(stream, sb => sb
            // extra sheet
            .AddSheet(new byte[,]
            {
                { 01, 02, 03, 04 },
                { 11, 12, 13, 14 },
                { 21, 22, 23, 24 },
            }));
    }

    // list of objects
    static void TestObject()
    {
        using var stream = File.Create($@"..\{nameof(TestObject)}.xlsx");
        
        SomeItems.AsEnumerable<object>().ToExcel(stream, s => s
            // extra sheet
            .AddSheet(SomeItems.AsEnumerable<object>().Skip(3)));
    }
}
