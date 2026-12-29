namespace ArrayToExcel;

public class CellText(string? value, bool wrapText = false) : ICellValue
{
    public virtual void Apply(Cell cell, uint row) => Apply(cell, value ?? string.Empty, wrapText);

    internal static void Apply(Cell cell, string value, bool wrapText)
    {
        cell.InlineString = CellDefault.NormCellText(value);
        cell.CellValue = null;
        cell.DataType = CellValues.InlineString;
        cell.StyleIndex = wrapText ? Styles.WrapText : Styles.Default;
    }
}
