namespace ArrayToExcel;

public class CellText(string? value, bool wrapText = false) : ICellValue
{
    public virtual void Apply(Cell cell, uint row)
        => Apply(cell, value, wrapText);

    internal static void Apply(Cell cell, string? value, bool wrapText)
    {
        if (wrapText)
        {
            cell.StyleIndex = Styles.WrapText;

            if (string.IsNullOrEmpty(value))
            {
                cell.DataType = CellValues.None;
                return;
            }
            cell.DataType = CellValues.String;
            cell.CellValue = CellDefault.NormCellText(value);
        }
        else
        {
            cell.StyleIndex = Styles.Default;

            if (string.IsNullOrEmpty(value))
            {
                cell.DataType = CellValues.None;
                return;
            }
            cell.DataType = CellValues.InlineString;
            cell.InlineString = CellDefault.NormCellText(value);
        }
    }
}
