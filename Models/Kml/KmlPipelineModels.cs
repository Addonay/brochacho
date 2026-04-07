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

public enum KmlOutputKind
{
    KmlFile,
    ZipArchive
}

public sealed record KmlGenerationOptions(
    bool SplitFiles = true
);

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
    string? Spectrum,
    int PointCount,
    int SectorCount,
    long SizeBytes)
{
    public string SpectrumDisplay => string.IsNullOrWhiteSpace(Spectrum) ? "COMBINED" : $"{Spectrum} MHz";

    public string FormattedSize => KmlDefinitions.FormatBytes(SizeBytes);
}

public sealed record KmlGenerationResult(
    string OutputName,
    byte[] OutputBytes,
    KmlOutputKind OutputKind,
    IReadOnlyList<KmlGeneratedFileResult> Files,
    int TotalRows,
    int PointOnlyRows,
    int SkippedRows,
    DateTimeOffset GeneratedAtUtc,
    IReadOnlyList<string> Warnings
);
