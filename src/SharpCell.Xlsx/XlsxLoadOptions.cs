using System;

namespace SharpCell.Xlsx;

/// <summary>
/// Optional limits for reading an XLSX package. Pass an instance to <see cref="XlsxReader"/>
/// to use smaller budgets than the compatibility overloads. These limits bound specific resources,
/// not total process memory or the time spent evaluating formulas.
/// </summary>
public sealed class XlsxLoadOptions
{
    /// <summary>Creates options with the standard bounded-load budgets.</summary>
    public XlsxLoadOptions()
    {
    }

    /// <summary>Maximum file bytes from the current stream position, including unused parts. Default 32 MiB.</summary>
    public int MaxInputBytes { get; init; } = 32 << 20;

    /// <summary>Maximum uncompressed bytes read from any one part per opening. Default 64 MiB.</summary>
    public long MaxPartBytes { get; init; } = 64L << 20;

    /// <summary>Maximum uncompressed bytes read across parts, including repeated reads. Default 128 MiB.</summary>
    public long MaxTotalBytes { get; init; } = 128L << 20;

    /// <summary>Maximum number of ZIP directory entries accepted, including unused parts. Default 4,096.</summary>
    public int MaxEntries { get; init; } = 4096;

    /// <summary>Maximum number of sheets, including chart sheets. Default 128.</summary>
    public int MaxSheets { get; init; } = 128;

    /// <summary>Maximum number of cell records across all worksheets, including blank cells. Default 500,000.</summary>
    public int MaxCells { get; init; } = 500_000;

    /// <summary>Maximum number of records in the shared string table. Default 500,000.</summary>
    public int MaxSharedStrings { get; init; } = 500_000;

    /// <summary>
    /// Maximum cells covered by all array formulas and spills together, including after recalculation.
    /// Default 250,000. Excess arrays produce calculation diagnostics.
    /// </summary>
    public long MaxSpillCells { get; init; } = 250_000;

    internal XlsxLimits Limits()
    {
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxInputBytes);
        ArgumentOutOfRangeException.ThrowIfGreaterThan(MaxInputBytes, Array.MaxLength);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxPartBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxTotalBytes);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxEntries);
        ArgumentOutOfRangeException.ThrowIfNegativeOrZero(MaxSheets);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxCells);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxSharedStrings);
        ArgumentOutOfRangeException.ThrowIfNegative(MaxSpillCells);
        return new XlsxLimits
        {
            MaxPartBytes = MaxPartBytes, MaxTotalBytes = MaxTotalBytes, MaxSpillCells = MaxSpillCells,
            MaxEntries = MaxEntries, MaxSheets = MaxSheets, MaxCells = MaxCells, MaxSharedStrings = MaxSharedStrings
        };
    }
}
