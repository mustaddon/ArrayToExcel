namespace ArrayToExcel;

public sealed class Cell
{
    public string? CellReference;
    public string? CellValue;
    public string? CellFormula;
    public string? InlineString;
    public CellValues? DataType;
    public uint StyleIndex;
}

public enum CellValues
{
    None,
    Boolean,
    Number,
    String,
    InlineString,
    Date,
    Error,
}
