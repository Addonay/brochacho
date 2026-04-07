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
    private const int SectorArcSteps = 32;
    private static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    private static readonly UTF8Encoding Utf8WithoutBom = new(false);

    // ──────────────────────────────────────────────
    //  All 10 styles from Form.cs (exact colors)
    // ──────────────────────────────────────────────
    private static readonly string FormStyles = string.Concat(
        // 1. placemarkStyle — normal point
        "<Style id=\"placemarkStyle\">",
            "<IconStyle>",
                "<color>ff0000e6</color>",
                "<scale>0.8</scale>",
                "<Icon><href>http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png</href></Icon>",
            "</IconStyle>",
            "<LabelStyle>",
                "<color>ff009900</color>",
                "<scale>0.0</scale>",
            "</LabelStyle>",
            "<LineStyle>",
                "<color>00E16941</color>",
                "<width>1</width>",
            "</LineStyle>",
        "</Style>",
        // 2. lowplacemarkStyle — low-speed point
        "<Style id=\"lowplacemarkStyle\">",
            "<IconStyle>",
                "<color>ffff0000</color>",
                "<scale>1.3</scale>",
                "<Icon><href>http://maps.google.com/mapfiles/kml/shapes/placemark_circle.png</href></Icon>",
            "</IconStyle>",
            "<LabelStyle>",
                "<color>ff34ff33</color>",
                "<scale>0.0</scale>",
            "</LabelStyle>",
            "<LineStyle>",
                "<color>00E16941</color>",
                "<width>1</width>",
            "</LineStyle>",
        "</Style>",
        // 3. SectorplacemarkStyle800
        "<Style id=\"SectorplacemarkStyle800\">",
            "<LineStyle><color>7f00ff00</color><width>2</width></LineStyle>",
            "<PolyStyle><color>7f00ff00</color><fill>1</fill></PolyStyle>",
        "</Style>",
        // 4. SectorplacemarkStyle900
        "<Style id=\"SectorplacemarkStyle900\">",
            "<LineStyle><color>ff0000e6</color><width>2</width></LineStyle>",
            "<PolyStyle><color>ff0000e6</color><fill>1</fill></PolyStyle>",
        "</Style>",
        // 5. SectorplacemarkStyle1800
        "<Style id=\"SectorplacemarkStyle1800\">",
            "<LineStyle><color>ffff3300</color><width>2</width></LineStyle>",
            "<PolyStyle><color>ffff3300</color><fill>1</fill></PolyStyle>",
        "</Style>",
        // 6. SectorplacemarkStyle2100
        "<Style id=\"SectorplacemarkStyle2100\">",
            "<LineStyle><color>ffff9900</color><width>2</width></LineStyle>",
            "<PolyStyle><color>ffff9900</color><fill>1</fill></PolyStyle>",
        "</Style>",
        // 7. SectorplacemarkStyle2300
        "<Style id=\"SectorplacemarkStyle2300\">",
            "<LineStyle><color>ffffff00</color><width>2</width></LineStyle>",
            "<PolyStyle><color>ffffff00</color><fill>1</fill></PolyStyle>",
        "</Style>",
        // 8. SectorplacemarkStyle2600
        "<Style id=\"SectorplacemarkStyle2600\">",
            "<LineStyle><color>ff00ffff</color><width>2</width></LineStyle>",
            "<PolyStyle><color>ff00ffff</color><fill>1</fill></PolyStyle>",
        "</Style>",
        // 9. SectorplacemarkStylelow — speed < 3 Mbps
        "<Style id=\"SectorplacemarkStylelow\">",
            "<LineStyle><color>ffff0000</color><width>2</width></LineStyle>",
            "<PolyStyle><color>ffff0000</color><fill>1</fill></PolyStyle>",
        "</Style>",
        // 10. SectorplacemarkStyledefault
        "<Style id=\"SectorplacemarkStyledefault\">",
            "<LineStyle><color>ff000099</color><width>2</width></LineStyle>",
            "<PolyStyle><color>ff000099</color><fill>1</fill></PolyStyle>",
        "</Style>");

    // ──────────────────────────────────────────────
    //  Public API
    // ──────────────────────────────────────────────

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

        ReportProgress(progress, KmlProgressPhase.ParsingWorkbook, "Workbook scanning completed", rowCount, rowCount, null);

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

        var warnings = new List<string>();
        var skippedRows = 0;
        var pointOnlyRows = 0;
        var totalRows = 0;
        var totalForProgress = Math.Max(expectedRowCount, 1);

        // ── Phase 1: Read all rows and aggregate duplicates (like Form.cs loaddata) ──
        // Key = "spectrum\0cellName" to group by both spectrum and cell.
        var aggregated = new Dictionary<string, AggregatedSite>(StringComparer.Ordinal);

        while (reader.Read())
        {
            totalRows += 1;

            var rowNumber = totalRows + 1;
            var normalized = TryNormalizeRow(reader, headerIndices, rowNumber, warnings, ref skippedRows);
            if (normalized is null)
            {
                continue;
            }

            var key = string.Concat(normalized.Value.Spectrum, "\0", normalized.Value.CellName);

            if (aggregated.TryGetValue(key, out var existing))
            {
                // Merge into existing site — matches Form.cs duplicate-site enrichment
                existing.MergeWith(normalized.Value);
            }
            else
            {
                aggregated[key] = new AggregatedSite(normalized.Value);
            }

            if (totalRows % 512 == 0)
            {
                ReportProgress(
                    progress,
                    KmlProgressPhase.ParsingWorkbook,
                    $"Reading row {totalRows:N0}",
                    Math.Min(totalRows, totalForProgress),
                    totalForProgress,
                    normalized.Value.Spectrum);
            }
        }

        // ── Phase 2: Build KML from aggregated sites ──
        var documents = new Dictionary<string, SpectrumDocumentBuilder>(StringComparer.Ordinal);

        var siteIndex = 0;
        var totalSites = aggregated.Count;
        foreach (var site in aggregated.Values)
        {
            var row = site.ToNormalizedRow();
            var document = GetOrCreateDocument(documents, row.Spectrum);
            document.AppendPoint(row);

            if (!document.AppendSector(row))
            {
                pointOnlyRows += 1;
            }

            siteIndex += 1;
            if (siteIndex % 256 == 0)
            {
                ReportProgress(
                    progress,
                    KmlProgressPhase.BuildingFiles,
                    $"Building KML — {siteIndex:N0} / {totalSites:N0} sites",
                    siteIndex,
                    totalSites,
                    row.Spectrum);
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

    // ──────────────────────────────────────────────
    //  Helpers — reading
    // ──────────────────────────────────────────────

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

    // ──────────────────────────────────────────────
    //  Row normalization — read all fields
    // ──────────────────────────────────────────────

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

        var dlRaw = NumberValue(ValueAt(reader, indices, KmlFieldKey.DlUserThroughput));
        var dlMbps = dlRaw / 1000d;
        var volume = NumberValue(ValueAt(reader, indices, KmlFieldKey.TotalDataVolume));
        var bandwidthStr = StringValue(ValueAt(reader, indices, KmlFieldKey.Bandwidth));
        var bandwidthNum = ParseBandwidth(bandwidthStr);
        double? trafficPerMhz = (volume is not null && bandwidthNum is > 0) ? volume / bandwidthNum : null;

        return new NormalizedRow(
            CellName: cellName,
            Spectrum: spectrum,
            Latitude: latitude.Value,
            Longitude: longitude.Value,
            UseLowStyle: dlMbps is < 3d,
            // identifiers
            CellId: cellId,
            SiteId: siteId,
            UniqueId: StringValue(ValueAt(reader, indices, KmlFieldKey.UniqueId)),
            PhysicalSiteId: StringValue(ValueAt(reader, indices, KmlFieldKey.PhysicalSiteId)),
            WCell: StringValue(ValueAt(reader, indices, KmlFieldKey.WCell)),
            // descriptors
            Foe: StringValue(ValueAt(reader, indices, KmlFieldKey.Foe)),
            County: StringValue(ValueAt(reader, indices, KmlFieldKey.County)),
            MimoConfig: StringValue(ValueAt(reader, indices, KmlFieldKey.MimoConfig)),
            SitePreference: StringValue(ValueAt(reader, indices, KmlFieldKey.SitePreference)),
            Region: StringValue(ValueAt(reader, indices, KmlFieldKey.Zone)),
            Carriers: StringValue(ValueAt(reader, indices, KmlFieldKey.Carriers)),
            MacroIbs: StringValue(ValueAt(reader, indices, KmlFieldKey.MacroIbs)),
            OnairDate: StringValue(ValueAt(reader, indices, KmlFieldKey.OnairDate)),
            SiteStatus: StringValue(ValueAt(reader, indices, KmlFieldKey.SiteStatus)),
            Vendor: StringValue(ValueAt(reader, indices, KmlFieldKey.Vendor)),
            Bandwidth: bandwidthStr,
            // performance
            Availability: NumberValue(ValueAt(reader, indices, KmlFieldKey.Availability)),
            Volume: volume,
            SpeedMbps: dlMbps,
            PsDrop: NumberValue(ValueAt(reader, indices, KmlFieldKey.PsDropCallRate)),
            TrafficPerMhz: trafficPerMhz,
            // sector geometry
            Azimuth: NumberValue(ValueAt(reader, indices, KmlFieldKey.Azimuth)),
            SectorRange: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorRange)),
            SectorHbw: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorHbw)),
            SectorAbh: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorAbh)),
            SectorMTilt: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorMTilt)),
            SectorETilt: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorETilt)),
            SectorDlRsBoost: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorDlRsBoost)),
            SectorPmax: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorPmax)),
            SectorR1: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorR1)),
            SectorR2: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorR2)),
            SectorR3: NumberValue(ValueAt(reader, indices, KmlFieldKey.SectorR3)));
    }

    // ──────────────────────────────────────────────
    //  Description builders — match Form.cs HTML
    // ──────────────────────────────────────────────

    /// <summary>Matches Form.cs getdescription() output format.</summary>
    private static string BuildPointDescription(in NormalizedRow r)
    {
        var sb = new StringBuilder(512);
        sb.Append("description <br/>");
        sb.Append("<br/><i>l_CellID:  ").Append(r.CellId).Append("</i>");
        sb.Append("<br/>SiteID:  ").Append(r.CellName);
        if (r.WCell.Length > 0) sb.Append("<br/>WCell:  ").Append(r.WCell);
        sb.Append("<br/>SITE_NAME:  ").Append(r.PhysicalSiteId);
        if (r.Foe.Length > 0) sb.Append("<br/>FOE:  ").Append(r.Foe);
        if (r.County.Length > 0) sb.Append("<br/>TAC:  ").Append(r.County);
        sb.Append("<br/>CI:  ").Append(r.UniqueId);
        if (r.MimoConfig.Length > 0) sb.Append("<br/>xTxR:  ").Append(r.MimoConfig);
        if (r.SitePreference.Length > 0) sb.Append("<br/>Site_Prefence:  ").Append(r.SitePreference);
        if (r.Region.Length > 0) sb.Append("<br/>REGION:  ").Append(r.Region);
        if (r.Carriers.Length > 0) sb.Append("<br/>Carrier_Count:  ").Append(r.Carriers);
        if (r.MacroIbs.Length > 0) sb.Append("<br/>Macro_IBS:  ").Append(r.MacroIbs);
        if (r.MimoConfig.Length > 0) sb.Append("<br/>Configuration:  ").Append(r.MimoConfig);
        if (r.OnairDate.Length > 0) sb.Append("<br/>ONAIR_DATE:  ").Append(r.OnairDate);
        if (r.SiteStatus.Length > 0) sb.Append("<br/>SITE_STATUS:  ").Append(r.SiteStatus);
        sb.Append("<br/>Spectrum:  ").Append(r.Spectrum);
        if (r.Bandwidth.Length > 0) sb.Append("<br/>Bandwidth:  ").Append(r.Bandwidth);
        if (r.Vendor.Length > 0) sb.Append("<br/>vendor  ").Append(r.Vendor);
        sb.Append("<br/>RNA:  ").Append(r.Availability?.ToString(Inv) ?? "0");
        sb.Append("<br/>Data Volume (MB):  ").Append(r.Volume?.ToString(Inv) ?? "0");
        sb.Append("<br/>Speed-avg (Mbps) :  ").Append(r.SpeedMbps?.ToString(Inv) ?? "0");
        sb.Append("<br/>PS_Drop :  ").Append(r.PsDrop?.ToString(Inv) ?? "0");
        sb.Append("<br/>Trafficpermhz: ").Append(r.TrafficPerMhz?.ToString(Inv) ?? "0");
        return sb.ToString();
    }

    /// <summary>Matches Form.cs getsectordesc() output format.</summary>
    private static string BuildSectorDescription(in NormalizedRow r)
    {
        var sb = new StringBuilder(512);
        sb.Append("description <br/>");
        sb.Append("<br/><i>l_CellID:  ").Append(r.CellId).Append("</i>");
        sb.Append("<br/>SiteID:  ").Append(r.CellName);
        if (r.WCell.Length > 0) sb.Append("<br/>WCell:  ").Append(r.WCell);
        sb.Append("<br/>SITE_NAME:  ").Append(r.PhysicalSiteId);
        sb.Append("<br/>");
        sb.Append("<br/>Spectrum:  ").Append(r.Spectrum);
        if (r.Bandwidth.Length > 0) sb.Append("<br/>Bandwidth:  ").Append(r.Bandwidth);
        sb.Append("<br/>Sec-Azmuth:  ").Append(r.Azimuth?.ToString(Inv) ?? "0");
        sb.Append("<br/>Sec-range:  ").Append(r.SectorRange?.ToString(Inv) ?? "0");
        sb.Append("<br/>ABH:  ").Append(r.SectorAbh?.ToString(Inv) ?? "0");
        sb.Append("<br/>M Tilt:  ").Append(r.SectorMTilt?.ToString(Inv) ?? "0");
        sb.Append("<br/>E Tilt:  ").Append(r.SectorETilt?.ToString(Inv) ?? "0");
        sb.Append("<br/>Hor BeamWidth:  ").Append(r.SectorHbw?.ToString(Inv) ?? "0");
        sb.Append("<br/>dlRsBoost:  ").Append(r.SectorDlRsBoost?.ToString(Inv) ?? "0");
        sb.Append("<br/>PMax(W):  ").Append(r.SectorPmax?.ToString(Inv) ?? "0");
        sb.Append("<br/>0-1.64KM(%):  ").Append(r.SectorR1?.ToString(Inv) ?? "0");
        sb.Append("<br/>1.64-3.36KM(%):  ").Append(r.SectorR2?.ToString(Inv) ?? "0");
        sb.Append("<br/>gt 3.36KM(%):  ").Append(r.SectorR3?.ToString(Inv) ?? "0");
        sb.Append("<br/>speed(Mbps):  ").Append(r.SpeedMbps?.ToString(Inv) ?? "0");
        sb.Append("<br/>");
        if (r.OnairDate.Length > 0) sb.Append("<br/>ONAIR_DATE:  ").Append(r.OnairDate);
        if (r.SiteStatus.Length > 0) sb.Append("<br/>SITE_STATUS:  ").Append(r.SiteStatus);
        return sb.ToString();
    }

    /// <summary>Resolves the sector styleUrl based on spectrum, matching Form.cs switch logic.</summary>
    private static string ResolveSectorStyleUrl(string spectrum, bool isLowSpeed)
    {
        if (isLowSpeed)
        {
            return "#SectorplacemarkStylelow";
        }

        return spectrum switch
        {
            "800" => "#SectorplacemarkStyle800",
            "900" => "#SectorplacemarkStyle900",
            "1800" => "#SectorplacemarkStyle1800",
            "2100" => "#SectorplacemarkStyle2100",
            "2300" => "#SectorplacemarkStyle2300",
            "2600" => "#SectorplacemarkStyle2600",
            _ => "#SectorplacemarkStyledefault"
        };
    }

    // ──────────────────────────────────────────────
    //  Generic helpers
    // ──────────────────────────────────────────────

    private static object? ValueAt(IExcelDataReader reader, IReadOnlyDictionary<KmlFieldKey, int> indices, KmlFieldKey key)
    {
        if (!indices.TryGetValue(key, out var columnIndex) || columnIndex < 0 || columnIndex >= reader.FieldCount)
        {
            return null;
        }

        return reader.GetValue(columnIndex);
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
        return Convert.ToString(value, Inv)?.Trim() ?? string.Empty;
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

        if (double.TryParse(value, NumberStyles.Float | NumberStyles.AllowThousands, Inv, out var parsed) &&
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

    private static double? ParseBandwidth(string raw)
    {
        if (string.IsNullOrWhiteSpace(raw))
        {
            return null;
        }

        var cleaned = raw.Replace(" ", "").Replace("MHz", "").Replace("Mhz", "");
        return double.TryParse(cleaned, NumberStyles.Float, Inv, out var v) && v > 0 ? v : null;
    }

    /// <summary>
    /// Escapes text for XML element content (matching XmlDocument.InnerText behavior).
    /// Only escapes &amp;, &lt;, &gt; — quotes are NOT escaped in element text.
    /// </summary>
    private static string EscapeXmlText(string value)
    {
        return value
            .Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace(">", "&gt;", StringComparison.Ordinal);
    }

    private static string EscapeXmlAttribute(string value)
    {
        return value
            .Replace("&", "&amp;", StringComparison.Ordinal)
            .Replace("<", "&lt;", StringComparison.Ordinal)
            .Replace(">", "&gt;", StringComparison.Ordinal)
            .Replace("\"", "&quot;", StringComparison.Ordinal);
    }

    // ──────────────────────────────────────────────
    //  Geodesic — identical to Form.cs
    // ──────────────────────────────────────────────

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

    // ──────────────────────────────────────────────
    //  NormalizedRow — carries all Form.cs fields
    // ──────────────────────────────────────────────

    private readonly record struct NormalizedRow(
        // core + geometry
        string CellName,
        string Spectrum,
        double Latitude,
        double Longitude,
        bool UseLowStyle,
        // identifiers
        string CellId,
        string SiteId,
        string UniqueId,
        string PhysicalSiteId,
        string WCell,
        // descriptors
        string Foe,
        string County,
        string MimoConfig,
        string SitePreference,
        string Region,
        string Carriers,
        string MacroIbs,
        string OnairDate,
        string SiteStatus,
        string Vendor,
        string Bandwidth,
        // performance
        double? Availability,
        double? Volume,
        double? SpeedMbps,
        double? PsDrop,
        double? TrafficPerMhz,
        // sector
        double? Azimuth,
        double? SectorRange,
        double? SectorHbw,
        double? SectorAbh,
        double? SectorMTilt,
        double? SectorETilt,
        double? SectorDlRsBoost,
        double? SectorPmax,
        double? SectorR1,
        double? SectorR2,
        double? SectorR3);

    // ──────────────────────────────────────────────
    //  AggregatedSite — deduplication like Form.cs
    // ──────────────────────────────────────────────

    /// <summary>
    /// Mutable accumulator matching Form.cs LTESite aggregation:
    /// duplicate CellName rows are merged by concatenating IDs,
    /// summing volume, and averaging speed.
    /// </summary>
    private sealed class AggregatedSite
    {
        // Core (from first row)
        public string CellName;
        public string Spectrum;
        public double Latitude;
        public double Longitude;

        // Concatenated with "/" on merge
        public string CellId;
        public string UniqueId;
        public string MimoConfig;
        public string Bandwidth;

        // From first row only
        public string SiteId;
        public string PhysicalSiteId;
        public string WCell;
        public string Foe;
        public string County;
        public string SitePreference;
        public string Region;
        public string Carriers;
        public string MacroIbs;
        public string OnairDate;
        public string SiteStatus;
        public string Vendor;

        // Performance — summed / averaged
        public double Availability;
        public double Volume;
        public double SpeedNum;   // sum of per-row speeds (for averaging)
        public double PsDrop;
        public int CellCount;

        // Sector geometry (from first row)
        public double? Azimuth;
        public double? SectorRange;
        public double? SectorHbw;
        public double? SectorAbh;
        public double? SectorMTilt;
        public double? SectorETilt;
        public double? SectorDlRsBoost;
        public double? SectorPmax;
        public double? SectorR1;
        public double? SectorR2;
        public double? SectorR3;

        public AggregatedSite(in NormalizedRow row)
        {
            CellName = row.CellName;
            Spectrum = row.Spectrum;
            Latitude = row.Latitude;
            Longitude = row.Longitude;
            CellId = row.CellId;
            UniqueId = row.UniqueId;
            MimoConfig = row.MimoConfig;
            Bandwidth = row.Bandwidth;
            SiteId = row.SiteId;
            PhysicalSiteId = row.PhysicalSiteId;
            WCell = row.WCell;
            Foe = row.Foe;
            County = row.County;
            SitePreference = row.SitePreference;
            Region = row.Region;
            Carriers = row.Carriers;
            MacroIbs = row.MacroIbs;
            OnairDate = row.OnairDate;
            SiteStatus = row.SiteStatus;
            Vendor = row.Vendor;
            Availability = row.Availability ?? 0d;
            Volume = row.Volume ?? 0d;
            SpeedNum = row.SpeedMbps ?? 0d;
            PsDrop = row.PsDrop ?? 0d;
            CellCount = 1;
            Azimuth = row.Azimuth;
            SectorRange = row.SectorRange;
            SectorHbw = row.SectorHbw;
            SectorAbh = row.SectorAbh;
            SectorMTilt = row.SectorMTilt;
            SectorETilt = row.SectorETilt;
            SectorDlRsBoost = row.SectorDlRsBoost;
            SectorPmax = row.SectorPmax;
            SectorR1 = row.SectorR1;
            SectorR2 = row.SectorR2;
            SectorR3 = row.SectorR3;
        }

        /// <summary>Merge a duplicate row — matches Form.cs enrichment logic.</summary>
        public void MergeWith(in NormalizedRow row)
        {
            CellId = CellId + "/" + row.CellId;
            UniqueId = UniqueId + "/" + row.UniqueId;
            MimoConfig = MimoConfig + "/" + row.MimoConfig;
            Bandwidth = Bandwidth + "/" + row.Bandwidth;
            Volume += row.Volume ?? 0d;
            SpeedNum += row.SpeedMbps ?? 0d;
            CellCount += 1;
        }

        /// <summary>Produce a finalized NormalizedRow with averaged speed.</summary>
        public NormalizedRow ToNormalizedRow()
        {
            var avgSpeed = CellCount > 0 ? SpeedNum / CellCount : SpeedNum;
            var bandwidthNum = ParseBandwidth(Bandwidth.Split('/')[0]);
            double? trafficPerMhz = (Volume > 0 && bandwidthNum is > 0) ? Volume / bandwidthNum : null;

            return new NormalizedRow(
                CellName: CellName,
                Spectrum: Spectrum,
                Latitude: Latitude,
                Longitude: Longitude,
                UseLowStyle: avgSpeed < 3d,
                CellId: CellId,
                SiteId: SiteId,
                UniqueId: UniqueId,
                PhysicalSiteId: PhysicalSiteId,
                WCell: WCell,
                Foe: Foe,
                County: County,
                MimoConfig: MimoConfig,
                SitePreference: SitePreference,
                Region: Region,
                Carriers: Carriers,
                MacroIbs: MacroIbs,
                OnairDate: OnairDate,
                SiteStatus: SiteStatus,
                Vendor: Vendor,
                Bandwidth: Bandwidth,
                Availability: Availability,
                Volume: Volume,
                SpeedMbps: avgSpeed,
                PsDrop: PsDrop,
                TrafficPerMhz: trafficPerMhz,
                Azimuth: Azimuth,
                SectorRange: SectorRange,
                SectorHbw: SectorHbw,
                SectorAbh: SectorAbh,
                SectorMTilt: SectorMTilt,
                SectorETilt: SectorETilt,
                SectorDlRsBoost: SectorDlRsBoost,
                SectorPmax: SectorPmax,
                SectorR1: SectorR1,
                SectorR2: SectorR2,
                SectorR3: SectorR3);
        }
    }

    // ──────────────────────────────────────────────
    //  SpectrumDocumentBuilder — Form.cs structure
    // ──────────────────────────────────────────────

    private sealed class SpectrumDocumentBuilder
    {
        private readonly StringBuilder _builder = new(32 * 1024);
        private bool _closed;

        public SpectrumDocumentBuilder(string spectrum)
        {
            Spectrum = spectrum;
            // Match Form.cs: <?xml ...?><kml xmlns="..."><Document> then ALL 10 styles
            _builder
                .Append("<?xml version=\"1.0\" encoding=\"utf-8\"?>")
                .Append("<kml xmlns=\"http://www.opengis.net/kml/2.2\">")
                .Append("<Document>")
                .Append(FormStyles);
        }

        public string Spectrum { get; }

        public int PointCount { get; private set; }

        public int SectorCount { get; private set; }

        /// <summary>
        /// Appends a point Placemark matching Form.cs structure:
        ///   name → styleUrl → description → Point/coordinates
        /// Coordinate format: "LON, LAT, 0" (with spaces after commas).
        /// </summary>
        public void AppendPoint(in NormalizedRow row)
        {
            var desc = EscapeXmlText(BuildPointDescription(row));
            _builder
                .Append("<Placemark>")
                .Append("<name>").Append(EscapeXmlText(row.CellName)).Append("</name>")
                .Append("<styleUrl>").Append(row.UseLowStyle ? "#lowplacemarkStyle" : "#placemarkStyle").Append("</styleUrl>")
                .Append("<description>").Append(desc).Append("</description>")
                .Append("<Point><coordinates>")
                .Append(row.Longitude.ToString(Inv))
                .Append(", ")
                .Append(row.Latitude.ToString(Inv))
                .Append(", 0")
                .Append("</coordinates></Point>")
                .Append("</Placemark>");

            PointCount += 1;
        }

        /// <summary>
        /// Appends a sector Placemark matching Form.cs:
        ///   name → description → styleUrl → Polygon(extrude, altitudeMode, outerBoundaryIs)
        /// Coordinates: "lon,lat,0 \n" per vertex, 32 arc steps.
        /// </summary>
        public bool AppendSector(in NormalizedRow row)
        {
            if (row.Azimuth is null || row.SectorRange is null || row.SectorHbw is null)
            {
                return false;
            }

            // Build sector coordinates matching Form.cs format
            var coordBuilder = new StringBuilder(2048);
            var startAz = (row.Azimuth.Value - row.SectorHbw.Value / 2d) % 360d;
            var endAz = (row.Azimuth.Value + row.SectorHbw.Value / 2d) % 360d;
            if (endAz < startAz)
            {
                endAz += 360d;
            }

            var angleStep = (endAz - startAz) / SectorArcSteps;

            // Center point first
            coordBuilder.AppendFormat(Inv, "{0},{1},0 \n", row.Longitude, row.Latitude);

            // Arc points
            for (var step = 0; step <= SectorArcSteps; step += 1)
            {
                var angle = startAz + step * angleStep;
                var point = DestinationPoint(row.Latitude, row.Longitude, row.SectorRange.Value, angle);
                coordBuilder.AppendFormat(Inv, "{0},{1},0 \n", point.Longitude, point.Latitude);
            }

            // Close with center point
            coordBuilder.AppendFormat(Inv, "{0},{1},0 \n", row.Longitude, row.Latitude);

            var desc = EscapeXmlText(BuildSectorDescription(row));
            var sectorStyleUrl = ResolveSectorStyleUrl(row.Spectrum, row.UseLowStyle);

            _builder
                .Append("<Placemark>")
                .Append("<name>").Append(EscapeXmlText($"sec-{row.CellName}")).Append("</name>")
                .Append("<description>").Append(desc).Append("</description>")
                .Append("<styleUrl>").Append(sectorStyleUrl).Append("</styleUrl>")
                .Append("<Polygon>")
                    .Append("<extrude>1</extrude>")
                    .Append("<altitudeMode>relativeToGround</altitudeMode>")
                    .Append("<outerBoundaryIs>")
                        .Append("<LinearRing>")
                            .Append("<coordinates>").Append(coordBuilder).Append("</coordinates>")
                        .Append("</LinearRing>")
                    .Append("</outerBoundaryIs>")
                .Append("</Polygon>")
                .Append("</Placemark>");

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
