using System.IO.Compression;
using System.Xml;

namespace ArrayToExcel;


public class ExcelBuilder
{
    internal static MemoryStream BuildStream(Action<Stream> fn)
    {
        var ms = new MemoryStream();

        try
        {
            fn(ms);
            ms.Position = 0;
            return ms;
        }
        catch
        {
            ms.Dispose();
            throw;
        }
    }

    public static MemoryStream Build<T>(IEnumerable<T> items, Action<SchemaBuilder<T>>? schema = null)
    {
        return BuildStream(ms => Build(ms, items, schema));
    }

    public static void Build<T>(Stream stream, IEnumerable<T> items, Action<SchemaBuilder<T>>? schema = null)
    {
        var builder = new SchemaBuilder<T>(items);
        schema?.Invoke(builder);
        CreateExcel(stream, new[] { builder.Schema }.Concat(builder.Childs));
    }

    public static bool DefaultWrapText = false;
    public static bool DefaultDateOnly = false;

    static void CreateExcel(Stream stream, IEnumerable<SheetSchema> sheetSchemas)
    {
        var schemas = sheetSchemas as List<SheetSchema> ?? sheetSchemas.ToList();

        using var zip = new ZipArchive(stream, ZipArchiveMode.Create, leaveOpen: true);

        var existNames = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var sheetNames = new string[schemas.Count];

        for (var i = 0; i < schemas.Count; i++)
        {
            sheetNames[i] = NormSheetName(schemas[i].SheetName, (uint)(i + 1), existNames);
            existNames.Add(sheetNames[i]);
        }

        WritePart(zip, "[Content_Types].xml", w => WriteContentTypes(w, schemas.Count));
        WritePart(zip, "_rels/.rels", WriteRootRels);
        WritePart(zip, "xl/workbook.xml", w => WriteWorkbook(w, schemas, sheetNames));
        WritePart(zip, "xl/_rels/workbook.xml.rels", w => WriteWorkbookRels(w, schemas.Count));
        WritePart(zip, "xl/styles.xml", WriteStyles);

        for (var i = 0; i < schemas.Count; i++)
            WritePart(zip, $"xl/worksheets/sheet{i + 1}.xml", w => WriteWorksheet(w, schemas[i]));
    }

    static void WritePart(ZipArchive zip, string path, Action<XmlWriter> write)
    {
        var entry = zip.CreateEntry(path, CompressionLevel.Optimal);

        using var stream = entry.Open();
        using var writer = XmlWriter.Create(stream, new XmlWriterSettings
        {
            Encoding = new UTF8Encoding(false),
            CloseOutput = false,
        });

        writer.WriteStartDocument();
        write(writer);
        writer.WriteEndDocument();
        writer.Flush();
    }

    static void WriteContentTypes(XmlWriter w, int sheetCount)
    {
        w.WriteStartElement("Types", _ctns);

        WriteContentTypeDefault(w, "xml", "application/xml");
        WriteContentTypeDefault(w, "rels", "application/vnd.openxmlformats-package.relationships+xml");

        WriteContentTypeOverride(w, "/xl/workbook.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml");
        WriteContentTypeOverride(w, "/xl/styles.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml");

        for (var i = 1; i <= sheetCount; i++)
            WriteContentTypeOverride(w, $"/xl/worksheets/sheet{i}.xml", "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml");

        w.WriteEndElement();
    }

    static void WriteContentTypeDefault(XmlWriter w, string extension, string contentType)
    {
        w.WriteStartElement("Default", _ctns);
        w.WriteAttributeString("Extension", extension);
        w.WriteAttributeString("ContentType", contentType);
        w.WriteEndElement();
    }

    static void WriteContentTypeOverride(XmlWriter w, string partName, string contentType)
    {
        w.WriteStartElement("Override", _ctns);
        w.WriteAttributeString("PartName", partName);
        w.WriteAttributeString("ContentType", contentType);
        w.WriteEndElement();
    }

    static void WriteRootRels(XmlWriter w)
    {
        w.WriteStartElement("Relationships", _relns);

        WriteRelationship(w, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument", "xl/workbook.xml", "R1");

        w.WriteEndElement();
    }

    static void WriteWorkbookRels(XmlWriter w, int sheetCount)
    {
        w.WriteStartElement("Relationships", _relns);

        WriteRelationship(w, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles", "styles.xml", "R1");

        for (var i = 1; i <= sheetCount; i++)
            WriteRelationship(w, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet", $"worksheets/sheet{i}.xml", SheetRelId(i));

        w.WriteEndElement();
    }

    static void WriteRelationship(XmlWriter w, string type, string target, string id)
    {
        w.WriteStartElement("Relationship", _relns);
        w.WriteAttributeString("Type", type);
        w.WriteAttributeString("Target", target);
        w.WriteAttributeString("Id", id);
        w.WriteEndElement();
    }

    static string SheetRelId(int sheetIndex) => "R" + (sheetIndex + 1).ToString(CultureInfo.InvariantCulture);

    static void WriteWorkbook(XmlWriter w, List<SheetSchema> schemas, string[] sheetNames)
    {
        w.WriteStartElement("workbook", _ns);
        w.WriteAttributeString("xmlns", "r", null, _rns);

        w.WriteStartElement("sheets", _ns);

        for (var i = 0; i < schemas.Count; i++)
        {
            w.WriteStartElement("sheet", _ns);
            w.WriteAttributeString("name", sheetNames[i]);
            w.WriteAttributeString("sheetId", (i + 1).ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("r", "id", _rns, SheetRelId(i + 1));
            w.WriteEndElement();
        }

        w.WriteEndElement();

        w.WriteStartElement("definedNames", _ns);

        for (var i = 0; i < schemas.Count; i++)
        {
            if (schemas[i].Columns.Count == 0)
                continue;

            var lastColumn = GetColReference(schemas[i].Columns.Count - 1);

            w.WriteStartElement("definedName", _ns);
            w.WriteAttributeString("name", "_xlnm._FilterDatabase");
            w.WriteAttributeString("localSheetId", i.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("hidden", "1");
            w.WriteString($"'{sheetNames[i].Replace("'", "''")}'!$A$1:${lastColumn}$1");
            w.WriteEndElement();
        }

        w.WriteEndElement();

        w.WriteEndElement();
    }

    static void WriteStyles(XmlWriter w)
    {
        w.WriteStartElement("styleSheet", _ns);

        // numbering formats
        w.WriteStartElement("numFmts", _ns);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("numFmt", _ns);
        w.WriteAttributeString("numFmtId", "3453");
        w.WriteAttributeString("formatCode", "0.00%");
        w.WriteEndElement();
        w.WriteEndElement();

        // fonts
        w.WriteStartElement("fonts", _ns);
        w.WriteAttributeString("count", "3");

        w.WriteStartElement("font", _ns);
        w.WriteEndElement();

        w.WriteStartElement("font", _ns);
        w.WriteStartElement("b", _ns);
        w.WriteEndElement();
        w.WriteStartElement("color", _ns);
        w.WriteAttributeString("rgb", "FFFFFFFF");
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteStartElement("font", _ns);
        w.WriteStartElement("u", _ns);
        w.WriteEndElement();
        w.WriteStartElement("color", _ns);
        w.WriteAttributeString("theme", "10");
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteEndElement();

        // fills
        w.WriteStartElement("fills", _ns);
        w.WriteAttributeString("count", "3");

        w.WriteStartElement("fill", _ns);
        w.WriteStartElement("patternFill", _ns);
        w.WriteAttributeString("patternType", "none");
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteStartElement("fill", _ns);
        w.WriteStartElement("patternFill", _ns);
        w.WriteAttributeString("patternType", "gray125");
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteStartElement("fill", _ns);
        w.WriteStartElement("patternFill", _ns);
        w.WriteAttributeString("patternType", "solid");
        w.WriteStartElement("fgColor", _ns);
        w.WriteAttributeString("rgb", "FF4F81BD");
        w.WriteEndElement();
        w.WriteStartElement("bgColor", _ns);
        w.WriteAttributeString("indexed", "64");
        w.WriteEndElement();
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteEndElement();

        // borders
        w.WriteStartElement("borders", _ns);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("border", _ns);
        w.WriteEndElement();
        w.WriteEndElement();

        // cell style formats
        w.WriteStartElement("cellStyleXfs", _ns);
        w.WriteAttributeString("count", "1");
        w.WriteStartElement("xf", _ns);
        w.WriteEndElement();
        w.WriteEndElement();

        // cell formats
        w.WriteStartElement("cellXfs", _ns);
        w.WriteAttributeString("count", "8");

        // 0 - reserved
        w.WriteStartElement("xf", _ns);
        w.WriteEndElement();

        // 1 - header
        w.WriteStartElement("xf", _ns);
        w.WriteAttributeString("fontId", "1");
        w.WriteAttributeString("fillId", "2");
        w.WriteAttributeString("borderId", "0");
        w.WriteAttributeString("xfId", "0");
        w.WriteAttributeString("applyFont", "1");
        w.WriteAttributeString("applyFill", "1");
        w.WriteAttributeString("applyAlignment", "1");
        w.WriteStartElement("alignment", _ns);
        w.WriteAttributeString("horizontal", "left");
        w.WriteAttributeString("vertical", "center");
        w.WriteAttributeString("wrapText", "0");
        w.WriteEndElement();
        w.WriteEndElement();

        // 2 - default
        w.WriteStartElement("xf", _ns);
        w.WriteAttributeString("applyAlignment", "1");
        w.WriteStartElement("alignment", _ns);
        w.WriteAttributeString("vertical", "top");
        w.WriteAttributeString("wrapText", "0");
        w.WriteEndElement();
        w.WriteEndElement();

        // 3 - wraptext
        w.WriteStartElement("xf", _ns);
        w.WriteAttributeString("applyAlignment", "1");
        w.WriteStartElement("alignment", _ns);
        w.WriteAttributeString("vertical", "top");
        w.WriteAttributeString("wrapText", "1");
        w.WriteEndElement();
        w.WriteEndElement();

        // 4 - date
        w.WriteStartElement("xf", _ns);
        w.WriteAttributeString("numFmtId", "14");
        w.WriteAttributeString("fontId", "0");
        w.WriteAttributeString("fillId", "0");
        w.WriteAttributeString("borderId", "0");
        w.WriteAttributeString("xfId", "0");
        w.WriteAttributeString("applyNumberFormat", "1");
        w.WriteAttributeString("applyAlignment", "1");
        w.WriteStartElement("alignment", _ns);
        w.WriteAttributeString("vertical", "top");
        w.WriteEndElement();
        w.WriteEndElement();

        // 5 - datetime
        w.WriteStartElement("xf", _ns);
        w.WriteAttributeString("numFmtId", "22");
        w.WriteAttributeString("fontId", "0");
        w.WriteAttributeString("fillId", "0");
        w.WriteAttributeString("borderId", "0");
        w.WriteAttributeString("xfId", "0");
        w.WriteAttributeString("applyNumberFormat", "1");
        w.WriteAttributeString("applyAlignment", "1");
        w.WriteStartElement("alignment", _ns);
        w.WriteAttributeString("vertical", "top");
        w.WriteEndElement();
        w.WriteEndElement();

        // 6 - hyperlink
        w.WriteStartElement("xf", _ns);
        w.WriteAttributeString("fontId", "2");
        w.WriteAttributeString("xfId", "0");
        w.WriteAttributeString("applyFont", "1");
        w.WriteAttributeString("applyAlignment", "1");
        w.WriteStartElement("alignment", _ns);
        w.WriteAttributeString("vertical", "top");
        w.WriteEndElement();
        w.WriteEndElement();

        // 7 - percentage
        w.WriteStartElement("xf", _ns);
        w.WriteAttributeString("numFmtId", "3453");
        w.WriteAttributeString("applyNumberFormat", "1");
        w.WriteAttributeString("applyAlignment", "1");
        w.WriteStartElement("alignment", _ns);
        w.WriteAttributeString("vertical", "top");
        w.WriteEndElement();
        w.WriteEndElement();

        w.WriteEndElement();

        w.WriteEndElement();
    }

    static void WriteWorksheet(XmlWriter w, SheetSchema sheetSchema)
    {
        w.WriteStartElement("worksheet", _ns);
        w.WriteStartElement("sheetFormatPr", _ns);
        w.WriteAttributeString("defaultRowHeight", "15");
        w.WriteEndElement();
        w.WriteStartElement("cols", _ns);

        if (sheetSchema.Columns.Count == 0)
        {
            w.WriteStartElement("col", _ns);
            w.WriteAttributeString("min", "1");
            w.WriteAttributeString("max", "1");
            w.WriteAttributeString("bestFit", "1");
            w.WriteEndElement();

            w.WriteEndElement();
            w.WriteStartElement("sheetData", _ns);
            w.WriteEndElement();
            w.WriteEndElement();
            return;
        }

        for (var i = 0; i < sheetSchema.Columns.Count; i++)
        {
            w.WriteStartElement("col", _ns);
            w.WriteAttributeString("min", (i + 1).ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("max", (i + 1).ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("width", sheetSchema.Columns[i].Width.ToString(CultureInfo.InvariantCulture));
            w.WriteAttributeString("bestFit", "1");
            w.WriteAttributeString("customWidth", "1");
            w.WriteEndElement();
        }

        w.WriteEndElement();

        WriteSheetData(w, sheetSchema);

        var lastColumn = GetColReference(sheetSchema.Columns.Count - 1);
        w.WriteStartElement("autoFilter", _ns);
        w.WriteAttributeString("ref", $"A1:{lastColumn}1");
        w.WriteEndElement();

        w.WriteEndElement();
    }

    static void WriteSheetData(XmlWriter w, SheetSchema sheetSchema)
    {
        var settings = new SheetSettings
        {
            WrapText = sheetSchema.WrapText ?? DefaultWrapText,
            DateOnly = sheetSchema.DateOnly ?? DefaultDateOnly,
        };
        var columns = sheetSchema.Columns;

        w.WriteStartElement("sheetData", _ns);

        w.WriteStartElement("row", _ns);
        w.WriteAttributeString("r", "1");

        for (var j = 0; j < columns.Count; j++)
            WriteCell(w, new Cell
            {
                CellReference = GetColReference(j) + "1",
                CellValue = CellDefault.NormCellText(columns[j].Name),
                DataType = CellValues.String,
                StyleIndex = Styles.Header,
            });

        w.WriteEndElement();

        var i = 1u;
        foreach (var item in sheetSchema.Items)
        {
            i++;
            var rowReference = i.ToString(CultureInfo.InvariantCulture);

            w.WriteStartElement("row", _ns);
            w.WriteAttributeString("r", rowReference);

            for (var j = 0; j < columns.Count; j++)
                WriteCell(w, GetCell(i, GetColReference(j) + rowReference, columns[j].Value?.Invoke(item), settings));

            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    static void WriteCell(XmlWriter w, Cell cell)
    {
        w.WriteStartElement("c", _ns);
        w.WriteAttributeString("r", cell.CellReference);
        w.WriteAttributeString("s", cell.StyleIndex.ToString(CultureInfo.InvariantCulture));

        if (cell.DataType == CellValues.Boolean)
            w.WriteAttributeString("t", "b");
        else if (cell.DataType == CellValues.Number)
            w.WriteAttributeString("t", "n");
        else if (cell.DataType == CellValues.String)
            w.WriteAttributeString("t", "str");
        else if (cell.DataType == CellValues.Date)
            w.WriteAttributeString("t", "d");
        else if (cell.DataType == CellValues.InlineString)
            w.WriteAttributeString("t", "inlineStr");
        else if (cell.DataType == CellValues.Error)
            w.WriteAttributeString("t", "e");

        if (cell.CellFormula != null)
        {
            w.WriteStartElement("f", _ns);
            w.WriteString(cell.CellFormula);
            w.WriteEndElement();
        }

        if (cell.DataType == CellValues.InlineString)
        {
            w.WriteStartElement("is", _ns);
            w.WriteStartElement("t", _ns);
            w.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");
            w.WriteString(cell.InlineString ?? string.Empty);
            w.WriteEndElement();
            w.WriteEndElement();
        }
        else if (!string.IsNullOrEmpty(cell.CellValue))
        {
            w.WriteStartElement("v", _ns);

            if (cell.DataType == CellValues.String)
                w.WriteAttributeString("xml", "space", "http://www.w3.org/XML/1998/namespace", "preserve");

            w.WriteString(cell.CellValue);
            w.WriteEndElement();
        }

        w.WriteEndElement();
    }

    static Cell GetCell(uint rowIndex, string cellReference, object? value, SheetSettings settings)
    {
        var cell = new Cell { CellReference = cellReference };

        if (value is ICellValue cellValue)
            cellValue.Apply(cell, rowIndex);
        else if (value is string str)
            CellText.Apply(cell, str, settings.WrapText);
        else if (value is DateTime dateTime)
            CellDate.Apply(cell, dateTime, settings.DateOnly);
        else if (value is DateTimeOffset dateTimeOffset)
            CellDate.Apply(cell, dateTimeOffset, settings.DateOnly);
#if NET6_0_OR_GREATER
        else if (value is DateOnly dateOnly)
            CellDate.Apply(cell, dateOnly);
#endif
        else if (value is Uri uri)
            CellHyperlink.Apply(cell, uri);
        else
            CellDefault.Apply(cell, value);

        return cell;
    }

    static string NormSheetName(string? value, uint sheetId, HashSet<string> existNames)
    {
        value = RegularExpressions.InvalidSheetNameChars().Replace(value ?? string.Empty, string.Empty).Trim().Trim('\'');

        if (value.Length > _maxSheetName)
            value = value.Substring(0, _maxSheetName).Trim();

        if (string.IsNullOrWhiteSpace(value) || existNames.Contains(value))
        {
            var index = sheetId;

            do
            {
                value = $"Sheet{index++}";
            }
            while (existNames.Contains(value));
        }

        return value;
    }

    static string GetColReference(int index)
    {
        var result = new List<char>();
        while (index >= _digits.Length)
        {
            int remainder = index % _digits.Length;
            index = index / _digits.Length - 1;
            result.Add(_digits[remainder]);
        }
        result.Add(_digits[index]);
        result.Reverse();
        return new string([.. result]);
    }

    static readonly string _digits = "ABCDEFGHIJKLMNOPQRSTUVWXYZ";

    const string _ns = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    const string _rns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    const string _ctns = "http://schemas.openxmlformats.org/package/2006/content-types";
    const string _relns = "http://schemas.openxmlformats.org/package/2006/relationships";
    
    const int _maxSheetName = 31;
}
