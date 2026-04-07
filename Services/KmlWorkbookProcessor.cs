using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.IO.Compression;
using System.Linq;
using System.Text;
using ExcelDataReader;
using primeagen.Models.Kml;

namespace primeagen.Services;

public sealed class KmlWorkbookProcessor
{
    private const double EarthRadiusMeters = 6_371_000d;
    private static readonly UTF8Encoding Utf8WithoutBom = new(false);

    private static readonly IReadOnlyDictionary<string, SpectrumStyle> SpectrumStyles =
        new Dictionary<string, SpectrumStyle>(StringComparer.Ordinal)
        {
            ["700"] = new("ff2a8fbd", "7f2a8fbd"),
            ["800"] = new("ff00aa55", "7f00aa55"),
            ["900"] = new("ffb55f00", "7fb55f00"),
            ["1800"] = new("ffe60000", "7fe60000"),
            ["2100"] = new("ff8a4fff", "7f8a4fff"),
            ["2300"] = new("ff0077cc", "7f0077cc"),
            ["2500"] = new("ff9b4d1b", "7f9b4d1b"),
            ["2600"] = new("ffcc0066", "7fcc0066"),
            ["3500"] = new("ff4f5968", "7f4f5968"),
        };

    public KmlWorkbookInspection Inspect(Stream stream, string fileName, IProgress<KmlGenerationProgress>? progress = null)
    {
        using var reader = ExcelReaderFactory.CreateReader(stream);
        var sheetName = reader.Name ?? "Sheet1";

        var headers = new List<string>();
        var sampleValues = new Dictionary<string, string>(StringComparer.Ordinal);
        var rowCount = 0;

        if (reader.Read())
        {
            headers = ReadHeaders(reader);
        }
        
        ReportProgress(progress, KmlProgressPhase.ParsingWorkbook, "Parsing workbook headers", 0, 0, null);

        while (reader.Read())
        {
            rowCount += 1;

            if (rowCount % 1000 == 0)
            {
                long currentPos = stream.CanSeek ? stream.Position : 0;
                long streamLen = stream.CanSeek && stream.Length > 0 ? stream.Length : 0;
                
                // Avoid overflow when converting to int for progress reporting if we scale down large files
                int scaledPos = (int)(currentPos >> 10);
                int scaledLen = (int)(streamLen >> 10);

                ReportProgress(progress, KmlProgressPhase.ParsingWorkbook, $"Scanning row {rowCount:N0}", scaledPos, scaledLen, null);
            }

            for (var columnIndex = 0; columnIndex < headers.Count; columnIndex += 1)
            {
                var header = headers[columnIndex];
                if (header.Length == 0 || sampleValues.ContainsKey(header))
                {
                    continue;
                }

                var value = StringValue(reader.GetValue(columnIndex));
                if (value.Length > 0)
                {
                    sampleValues[header] = value;
                }
            }
        }
        
        ReportProgress(progress, KmlProgressPhase.ParsingWorkbook, $"Workbook scanning completed", rowCount, rowCount, null);

        var visibleHeaders = headers.Where(header => header.Length > 0).ToArray();
        return new KmlWorkbookInspection(
            fileName,
            sheetName,
            rowCount,
            headers.Count,
            visibleHeaders,
            sampleValues,
            KmlDefinitions.SuggestMapping(visibleHeaders));
    }

    public KmlGenerationResult Generate(
        Stream stream,
        string fileName,
        IReadOnlyDictionary<KmlFieldKey, string?> mapping,
        int expectedRowCount,
        IProgress<KmlGenerationProgress>? progress = null)
    {
        using var reader = ExcelReaderFactory.CreateReader(stream);
        ReportProgress(progress, KmlProgressPhase.ParsingWorkbook, "Parsing workbook", 0, 1, null);

        if (!reader.Read())
        {
            return CreateEmptyResult(fileName);
        }

        var headers = ReadHeaders(reader);
        var headerIndices = CreateHeaderIndexLookup(headers, mapping);
        EnsureRequiredMappings(headerIndices);

        ReportProgress(progress, KmlProgressPhase.ParsingWorkbook, "Workbook parsed", 1, 1, null);

        var documents = new Dictionary<string, SpectrumDocumentBuilder>(StringComparer.Ordinal);
        var warnings = new List<string>();
        var skippedRows = 0;
        var pointOnlyRows = 0;
        var totalRows = 0;
        var totalForProgress = Math.Max(expectedRowCount, 1);

        while (reader.Read())
        {
            totalRows += 1;

            var rowNumber = totalRows + 1;
            var normalized = TryNormalizeRow(reader, headerIndices, rowNumber, warnings, ref skippedRows);
            if (normalized is null)
            {
                continue;
            }

            var document = GetOrCreateDocument(documents, normalized.Value.Spectrum);
            document.AppendPoint(normalized.Value);

            if (!document.AppendSector(normalized.Value))
            {
                pointOnlyRows += 1;
            }

            if (totalRows % 512 == 0)
            {
                ReportProgress(
                    progress,
                    KmlProgressPhase.BuildingFiles,
                    $"Building KML files for {normalized.Value.Spectrum} MHz",
                    Math.Min(totalRows, totalForProgress),
                    totalForProgress,
                    normalized.Value.Spectrum);
            }
        }

        if (pointOnlyRows > 0)
        {
            warnings.Add($"{pointOnlyRows} rows were exported as points only because sector geometry was incomplete.");
        }

        if (skippedRows > warnings.Count(warning => warning.StartsWith("Skipped row ", StringComparison.Ordinal)))
        {
            var additionalSkipped = skippedRows - warnings.Count(warning => warning.StartsWith("Skipped row ", StringComparison.Ordinal));
            warnings.Add($"{additionalSkipped} more rows were skipped for missing required mapped values.");
        }

        ReportProgress(
            progress,
            KmlProgressPhase.BuildingFiles,
            documents.Count == 0 ? "No valid rows were available for KML generation" : "Finalizing grouped KML files",
            Math.Min(totalRows, totalForProgress),
            totalForProgress,
            null);

        var generatedFiles = new List<KmlGeneratedFileResult>(documents.Count);
        using var archiveStream = new MemoryStream();
        using (var archive = new ZipArchive(archiveStream, ZipArchiveMode.Create, true))
        {
            var orderedDocuments = documents.Values.OrderBy(static document => document.Spectrum, StringComparer.Ordinal).ToArray();
            var totalDocuments = Math.Max(orderedDocuments.Length, 1);

            for (var index = 0; index < orderedDocuments.Length; index += 1)
            {
                var document = orderedDocuments[index];
                ReportProgress(
                    progress,
                    KmlProgressPhase.Zipping,
                    $"Packaging ZIP archive for {document.Spectrum} MHz",
                    index,
                    totalDocuments,
                    document.Spectrum);

                generatedFiles.Add(document.WriteToArchive(archive));
            }
        }

        ReportProgress(progress, KmlProgressPhase.Zipping, "ZIP archive ready", 1, 1, null);

        return new KmlGenerationResult(
            $"{Path.GetFileNameWithoutExtension(fileName)}-kml.zip",
            archiveStream.ToArray(),
            generatedFiles,
            totalRows,
            pointOnlyRows,
            skippedRows,
            DateTimeOffset.UtcNow,
            warnings);
    }

    private static KmlGenerationResult CreateEmptyResult(string fileName)
    {
        return new KmlGenerationResult(
            $"{Path.GetFileNameWithoutExtension(fileName)}-kml.zip",
            [],
            [],
            0,
            0,
            0,
            DateTimeOffset.UtcNow,
            []);
    }

    private static List<string> ReadHeaders(IExcelDataReader reader)
    {
        var headers = new List<string>(reader.FieldCount);
        for (var columnIndex = 0; columnIndex < reader.FieldCount; columnIndex += 1)
        {
            headers.Add(StringValue(reader.GetValue(columnIndex)));
        }

        return headers;
    }

    private static Dictionary<KmlFieldKey, int> CreateHeaderIndexLookup(
        IReadOnlyList<string> headers,
        IReadOnlyDictionary<KmlFieldKey, string?> mapping)
    {
        var lookup = new Dictionary<string, int>(StringComparer.Ordinal);
        for (var index = 0; index < headers.Count; index += 1)
        {
            lookup[headers[index]] = index;
        }

        var indices = new Dictionary<KmlFieldKey, int>(KmlDefinitions.FieldDefinitions.Count);
        foreach (var definition in KmlDefinitions.FieldDefinitions)
        {
            var mappedHeader = mapping.GetValueOrDefault(definition.Key);
            indices[definition.Key] = mappedHeader is not null && lookup.TryGetValue(mappedHeader, out var index)
                ? index
                : -1;
        }

        return indices;
    }

    private static void EnsureRequiredMappings(IReadOnlyDictionary<KmlFieldKey, int> headerIndices)
    {
        var missingRequired = KmlDefinitions.FieldDefinitions
            .Where(definition => definition.Required && headerIndices.GetValueOrDefault(definition.Key) < 0)
            .Select(definition => definition.Label)
            .ToArray();

        if (missingRequired.Length == 0)
        {
            return;
        }

        throw new InvalidOperationException(
            $"Required mappings are missing or invalid: {string.Join(", ", missingRequired)}.");
    }

    private static SpectrumDocumentBuilder GetOrCreateDocument(
        IDictionary<string, SpectrumDocumentBuilder> documents,
        string spectrum)
    {
        if (documents.TryGetValue(spectrum, out var existing))
        {
            return existing;
        }

        var created = new SpectrumDocumentBuilder(spectrum);
        documents[spectrum] = created;
        return created;
    }

    private static NormalizedRow? TryNormalizeRow(
        IExcelDataReader reader,
        IReadOnlyDictionary<KmlFieldKey, int> indices,
        int rowNumber,
        ICollection<string> warnings,
        ref int skippedRows)
    {
        var spectrum = KmlDefinitions.NormalizeSpectrum(ValueAt(reader, indices, KmlFieldKey.Spectrum));
        var cellName = StringValue(ValueAt(reader, indices, KmlFieldKey.CellName));
        var cellId = StringValue(ValueAt(reader, indices, KmlFieldKey.CellId));
        var siteId = StringValue(ValueAt(reader, indices, KmlFieldKey.SiteId));
        var latitude = NumberValue(ValueAt(reader, indices, KmlFieldKey.Latitude));
        var longitude = NumberValue(ValueAt(reader, indices, KmlFieldKey.Longitude));

        if (string.IsNullOrWhiteSpace(spectrum) ||
            string.IsNullOrWhiteSpace(cellName) ||
            string.IsNullOrWhiteSpace(cellId) ||
            string.IsNullOrWhiteSpace(siteId) ||
            latitude is null ||
            longitude is null)
        {
            skippedRows += 1;
            if (warnings.Count < 10)
            {
                warnings.Add($"Skipped row {rowNumber} due to missing required mapped values.");
            }

            return null;
        }

        var dlUserThroughputRaw = NumberValue(ValueAt(reader, indices, KmlFieldKey.DlUserThroughput));
        var dlUserThroughputMbps = dlUserThroughputRaw is null ? null : dlUserThroughputRaw / 1000d;
        var psDropCallRate = NumberValue(ValueAt(reader, indices, KmlFieldKey.PsDropCallRate));
        var totalDataVolume = NumberValue(ValueAt(reader, indices, KmlFieldKey.TotalDataVolume));

        var description = BuildRowDescription(
            cellId,
            siteId,
            StringValue(ValueAt(reader, indices, KmlFieldKey.PhysicalSiteId)),
            StringValue(ValueAt(reader, indices, KmlFieldKey.Zone)),
            StringValue(ValueAt(reader, indices, KmlFieldKey.Town)),
            StringValue(ValueAt(reader, indices, KmlFieldKey.County)),
            StringValue(ValueAt(reader, indices, KmlFieldKey.Vendor)),
            StringValue(ValueAt(reader, indices, KmlFieldKey.Foe)),
            spectrum,
            StringValue(ValueAt(reader, indices, KmlFieldKey.Bandwidth)),
            StringValue(ValueAt(reader, indices, KmlFieldKey.MimoConfig)),
            StringValue(ValueAt(reader, indices, KmlFieldKey.Carriers)),
            dlUserThroughputMbps,
            psDropCallRate,
            totalDataVolume);

        return new NormalizedRow(
            cellName,
            spectrum,
            latitude.Value,
            longitude.Value,
            description,
            dlUserThroughputMbps is < 3d,
            NumberValue(ValueAt(reader, indices, KmlFieldKey.Azimuth)),
            NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorRange)),
            NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorHbw)));
    }

    private static object? ValueAt(IExcelDataReader reader, IReadOnlyDictionary<KmlFieldKey, int> indices, KmlFieldKey key)
    {
        if (!indices.TryGetValue(key, out var columnIndex) || columnIndex < 0 || columnIndex >= reader.FieldCount)
        {
            return null;
        }

        return reader.GetValue(columnIndex);
    }

    private static string BuildRowDescription(
        string cellId,
        string siteId,
        string physicalSiteId,
        string zone,
        string town,
        string county,
        string vendor,
        string foe,
        string spectrum,
        string bandwidth,
        string mimoConfig,
        string carriers,
        double? dlUserThroughputMbps,
        double? psDropCallRate,
        double? totalDataVolume)
    {
        var builder = new StringBuilder(256);
        AppendDescriptionLine(builder, "Cell ID", cellId);
        AppendDescriptionLine(builder, "Site ID", siteId);
        AppendDescriptionLine(builder, "Physical Site", physicalSiteId);
        AppendDescriptionLine(builder, "Zone", zone);
        AppendDescriptionLine(builder, "Town", town);
        AppendDescriptionLine(builder, "County", county);
        AppendDescriptionLine(builder, "Vendor", vendor);
        AppendDescriptionLine(builder, "Engineer", foe);
        AppendDescriptionLine(builder, "Spectrum", spectrum);
        AppendDescriptionLine(builder, "Bandwidth", bandwidth);
        AppendDescriptionLine(builder, "MIMO", mimoConfig);
        AppendDescriptionLine(builder, "Carriers", carriers);
        AppendDescriptionLine(builder, "DL Throughput (Mbps)", dlUserThroughputMbps?.ToString("0.00", CultureInfo.InvariantCulture) ?? "N/A");
        AppendDescriptionLine(builder, "PS Drop Rate", psDropCallRate?.ToString("0.000", CultureInfo.InvariantCulture) ?? "N/A");
        AppendDescriptionLine(builder, "Data Volume", totalDataVolume?.ToString("0.00", CultureInfo.InvariantCulture) ?? "N/A");
        return EscapeXml(builder.ToString());
    }

    private static void AppendDescriptionLine(StringBuilder builder, string label, string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return;
        }

        if (builder.Length > 0)
        {
            builder.Append('\n');
        }

        builder.Append(label).Append(": ").Append(value);
    }

    private static void ReportProgress(
        IProgress<KmlGenerationProgress>? progress,
        KmlProgressPhase phase,
        string message,
        int completed,
        int total,
        string? currentSpectrum)
    {
        if (progress is null)
        {
            return;
        }

        int? percent = null;
        if (total > 0)
        {
            percent = (int)Math.Min(100, Math.Round(completed * 100d / total, MidpointRounding.AwayFromZero));
        }

        progress.Report(new KmlGenerationProgress(phase, message, completed, total, percent, currentSpectrum));
    }

    private static string StringValue(object? value)
    {
        return Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim() ?? string.Empty;
    }

    private static double? NumberValue(object? value)
    {
        if (value is null)
        {
            return null;
        }

        return value switch
        {
            double number when double.IsFinite(number) => number,
            float number when float.IsFinite(number) => number,
            decimal number => (double)number,
            byte number => number,
            sbyte number => number,
            short number => number,
            ushort number => number,
            int number => number,
            uint number => number,
            long number => number,
            ulong number when number <= long.MaxValue => number,
            _ => TryParseNumber(StringValue(value))
        };
    }

    private static double? TryParseNumber(string value)
    {
        if (string.IsNullOrWhiteSpace(value))
        {
            return null;
        }

        if (double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.InvariantCulture, out var parsed) &&
            double.IsFinite(parsed))
        {
            return parsed;
        }

        if (double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, CultureInfo.CurrentCulture, out parsed) &&
            double.IsFinite(parsed))
        {
            return parsed;
        }

        return null;
    }

    private static string EscapeXml(string value)
    {
        return value
            .Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace(">", "&gt;", StringComparison.Ordinal)
            .Replace("\"", "&quot;", StringComparison.Ordinal)
            .Replace("'", "&apos;", StringComparison.Ordinal);
    }

    private static string BuildStyleDefinition(string spectrum)
    {
        var palette = SpectrumStyles.TryGetValue(spectrum, out var style)
            ? style
            : new SpectrumStyle("ff4f5968", "7f4f5968");

        return string.Concat(
            "<Style id=\"point-normal\">",
            "<IconStyle><color>", palette.PointColor, "</color><scale>0.8</scale><Icon><href>http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png</href></Icon></IconStyle>",
            "<LabelStyle><scale>0</scale></LabelStyle>",
            "</Style>",
            "<Style id=\"point-low\">",
            "<IconStyle><color>ff0000ff</color><scale>1.2</scale><Icon><href>http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png</href></Icon></IconStyle>",
            "<LabelStyle><scale>0</scale></LabelStyle>",
            "</Style>",
            "<Style id=\"sector-normal\">",
            "<LineStyle><color>", palette.SectorColor, "</color><width>1.5</width></LineStyle>",
            "<PolyStyle><color>", palette.SectorColor, "</color><fill>1</fill></PolyStyle>",
            "</Style>");
    }

    private static double ToRadians(double degrees) => degrees * Math.PI / 180d;

    private static double ToDegrees(double radians) => radians * 180d / Math.PI;

    private static (double Latitude, double Longitude) DestinationPoint(
        double latitude,
        double longitude,
        double distanceMeters,
        double bearingDegrees)
    {
        var latitudeRadians = ToRadians(latitude);
        var longitudeRadians = ToRadians(longitude);
        var bearingRadians = ToRadians(bearingDegrees);
        var angularDistance = distanceMeters / EarthRadiusMeters;

        var destinationLatitude = Math.Asin(
            Math.Sin(latitudeRadians) * Math.Cos(angularDistance) +
            Math.Cos(latitudeRadians) * Math.Sin(angularDistance) * Math.Cos(bearingRadians));

        var destinationLongitude = longitudeRadians + Math.Atan2(
            Math.Sin(bearingRadians) * Math.Sin(angularDistance) * Math.Cos(latitudeRadians),
            Math.Cos(angularDistance) - Math.Sin(latitudeRadians) * Math.Sin(destinationLatitude));

        return (ToDegrees(destinationLatitude), ToDegrees(destinationLongitude));
    }

    private readonly record struct SpectrumStyle(string PointColor, string SectorColor);

    private readonly record struct NormalizedRow(
        string CellName,
        string Spectrum,
        double Latitude,
        double Longitude,
        string Description,
        bool UseLowStyle,
        double? Azimuth,
        double? SectorRange,
        double? SectorHbw);

    private sealed class SpectrumDocumentBuilder
    {
        private readonly StringBuilder _builder = new(32 * 1024);
        private bool _closed;

        public SpectrumDocumentBuilder(string spectrum)
        {
            Spectrum = spectrum;
            _builder
                .Append("<?xml version=\"1.0\" encoding=\"UTF-8\"?>")
                .Append("<kml xmlns=\"http://www.opengis.net/kml/2.2\"><Document><name>")
                .Append(EscapeXml(spectrum))
                .Append("</name>")
                .Append(BuildStyleDefinition(spectrum));
        }

        public string Spectrum { get; }

        public int PointCount { get; private set; }

        public int SectorCount { get; private set; }

        public void AppendPoint(in NormalizedRow row)
        {
            _builder
                .Append("<Placemark><name>")
                .Append(EscapeXml(row.CellName))
                .Append("</name><styleUrl>")
                .Append(row.UseLowStyle ? "#point-low" : "#point-normal")
                .Append("</styleUrl><description>")
                .Append(row.Description)
                .Append("</description><Point><coordinates>")
                .Append(row.Longitude.ToString("G17", CultureInfo.InvariantCulture))
                .Append(',')
                .Append(row.Latitude.ToString("G17", CultureInfo.InvariantCulture))
                .Append(",0</coordinates></Point></Placemark>");

            PointCount += 1;
        }

        public bool AppendSector(in NormalizedRow row)
        {
            if (row.Azimuth is null || row.SectorRange is null || row.SectorHbw is null)
            {
                return false;
            }

            var startAzimuth = ((row.Azimuth.Value - row.SectorHbw.Value / 2d) % 360d + 360d) % 360d;
            var endAzimuth = ((row.Azimuth.Value + row.SectorHbw.Value / 2d) % 360d + 360d) % 360d;
            if (endAzimuth < startAzimuth)
            {
                endAzimuth += 360d;
            }

            const int steps = 24;
            var angleStep = (endAzimuth - startAzimuth) / steps;

            _builder
                .Append("<Placemark><name>")
                .Append(EscapeXml($"sec-{row.CellName}"))
                .Append("</name><styleUrl>#sector-normal</styleUrl><description>")
                .Append(row.Description)
                .Append("</description><Polygon><outerBoundaryIs><LinearRing><coordinates>")
                .Append(row.Longitude.ToString("G17", CultureInfo.InvariantCulture))
                .Append(',')
                .Append(row.Latitude.ToString("G17", CultureInfo.InvariantCulture))
                .Append(",0");

            for (var step = 0; step <= steps; step += 1)
            {
                var angle = startAzimuth + step * angleStep;
                var point = DestinationPoint(row.Latitude, row.Longitude, row.SectorRange.Value, angle);
                _builder
                    .Append(' ')
                    .Append(point.Longitude.ToString("G17", CultureInfo.InvariantCulture))
                    .Append(',')
                    .Append(point.Latitude.ToString("G17", CultureInfo.InvariantCulture))
                    .Append(",0");
            }

            _builder
                .Append(' ')
                .Append(row.Longitude.ToString("G17", CultureInfo.InvariantCulture))
                .Append(',')
                .Append(row.Latitude.ToString("G17", CultureInfo.InvariantCulture))
                .Append(",0</coordinates></LinearRing></outerBoundaryIs></Polygon></Placemark>");

            SectorCount += 1;
            return true;
        }

        public KmlGeneratedFileResult WriteToArchive(ZipArchive archive)
        {
            if (!_closed)
            {
                _builder.Append("</Document></kml>");
                _closed = true;
            }

            var fileName = $"kml-{Spectrum}.kml";
            var entry = archive.CreateEntry(fileName, CompressionLevel.Fastest);
            long sizeBytes = 0;

            using var entryStream = entry.Open();
            using var writer = new StreamWriter(entryStream, Utf8WithoutBom, 16 * 1024, leaveOpen: false);
            foreach (var chunk in _builder.GetChunks())
            {
                sizeBytes += Utf8WithoutBom.GetByteCount(chunk.Span);
                writer.Write(chunk.Span);
            }

            writer.Flush();

            return new KmlGeneratedFileResult(fileName, Spectrum, PointCount, SectorCount, sizeBytes);
        }
    }
}
