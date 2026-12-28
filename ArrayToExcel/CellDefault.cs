using DocumentFormat.OpenXml.Spreadsheet;
using System.Globalization;
using System;
using System.Numerics;
using ArrayToExcel._internal;
using System.Collections.Generic;

namespace ArrayToExcel;

public class CellDefault(object? value) : ICellValue
{
    public virtual void Apply(Cell cell, uint row) => Apply(cell, value);

    internal static void Apply(Cell cell, object? value)
    {
        cell.CellValue = GetCellValue(value);
        cell.DataType = GetCellType(value);
        cell.StyleIndex = Styles.Default;
    }

    static CellValue GetCellValue(object? value)
    {
        if (value == null) return new();

        if (value is bool boolVal)
            return new(_boolVals[boolVal ? 1 : 0]);

        if (TryFormatNonFinite(value, out var nonFinite))
            return new(NormCellText(nonFinite));

        if (_numericTypes.Contains(value.GetType()) && value is IFormattable formattable)
            return new(formattable.ToString(null, _cultureInfo));

        return new(NormCellText(value.ToString()!));
    }

    static bool TryFormatNonFinite(object value, out string text)
    {
        switch (value)
        {
            case double d when double.IsNaN(d) || double.IsInfinity(d):
                text = double.IsNaN(d) ? "NaN" : d > 0 ? "Infinity" : "-Infinity";
                return true;
            case float f when float.IsNaN(f) || float.IsInfinity(f):
                text = float.IsNaN(f) ? "NaN" : f > 0 ? "Infinity" : "-Infinity";
                return true;
#if NET6_0_OR_GREATER
            case Half h when Half.IsNaN(h) || Half.IsInfinity(h):
                text = Half.IsNaN(h) ? "NaN" : Half.IsNegative(h) ? "-Infinity" : "Infinity";
                return true;
#endif
            default:
                text = string.Empty;
                return false;
        }
    }


    internal static string NormCellText(string value)
    {
        return RegularExpressions.InvalidXmlChars().Replace(value.Length > _maxCellText ? value.Substring(0, _maxCellText) : value, string.Empty);
    }

    static CellValues GetCellType(object? value)
    {
        if (value == null)
            return CellValues.String;

        if (value is bool)
            return CellValues.Boolean;

        if (TryFormatNonFinite(value, out _))
            return CellValues.String;

        if (_numericTypes.Contains(value.GetType()))
            return CellValues.Number;

        return CellValues.String;
    }

    static readonly HashSet<Type> _numericTypes = [
        typeof(byte),
        typeof(sbyte),
        typeof(short),
        typeof(ushort),
        typeof(int),
        typeof(uint),
        typeof(long),
        typeof(ulong),
        typeof(double),
        typeof(decimal),
        typeof(float),
        typeof(BigInteger),
        typeof(nint),
        typeof(nuint),
#if NET6_0_OR_GREATER
        typeof(Half),
#endif
#if NET8_0_OR_GREATER
        typeof(Int128),
        typeof(UInt128),
#endif
        ];

    static readonly CultureInfo _cultureInfo = CultureInfo.GetCultureInfo("en-US");
    static readonly string[] _boolVals = ["0", "1"];

    const int _maxCellText = 32767;
}
