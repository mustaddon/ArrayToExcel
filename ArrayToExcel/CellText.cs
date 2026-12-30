namespace ArrayToExcel;

public class CellText(string? value, bool wrapText = false) : ICellValue
{
    public virtual void Apply(Cell cell, uint row) => Apply(cell, value ?? string.Empty, wrapText);

    internal static void Apply(Cell cell, string value, bool wrapText)
    {
        if (wrapText)
        {
            cell.CellValue = CellDefault.NormCellText(value);
            cell.DataType = CellValues.String;
            cell.StyleIndex = Styles.WrapText;
        }
        else
        {
            cell.InlineString = CellDefault.NormCellText(value);
            cell.DataType = CellValues.InlineString;
            cell.StyleIndex = Styles.Default;
        }
    }
}
