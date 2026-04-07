using System;
using System.Collections.Generic;

namespace primeagen.Models.Kml;

public enum KmlProgressPhase
{
    ReadingHeaders,
    ParsingWorkbook,
    NormalizingRows,
    BuildingFiles,
    Zipping
}

public sealed record KmlWorkbookInspection(
    string FileName,
    string SheetName,
    int RowCount,
    int ColumnCount,
    IReadOnlyList<string> Headers,
    IReadOnlyDictionary<string, string> SampleValues,
    IReadOnlyDictionary<KmlFieldKey, string?> SuggestedMapping
);

public sealed record KmlGenerationProgress(
    KmlProgressPhase Phase,
    string Message,
    int Completed,
    int Total,
    int? Percent,
    string? CurrentSpectrum
);

public sealed record KmlGeneratedFileResult(
    string Name,
    string Spectrum,
    int PointCount,
    int SectorCount,
    long SizeBytes)
{
    public string SpectrumDisplay => $"{Spectrum} MHz";

    public string FormattedSize => KmlDefinitions.FormatBytes(SizeBytes);
}

public sealed record KmlGenerationResult(
    string ArchiveName,
    byte[] ArchiveBytes,
    IReadOnlyList<KmlGeneratedFileResult> Files,
    int TotalRows,
    int PointOnlyRows,
    int SkippedRows,
    DateTimeOffset GeneratedAtUtc,
    IReadOnlyList<string> Warnings
);
