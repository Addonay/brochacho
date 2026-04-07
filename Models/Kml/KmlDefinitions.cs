using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Text.RegularExpressions;

namespace primeagen.Models.Kml;

public enum KmlFieldKey
{
    CellName,
    CellId,
    SiteId,
    UniqueId,
    PhysicalSiteId,
    Zone,
    Town,
    County,
    Vendor,
    Foe,
    MimoConfig,
    Carriers,
    Spectrum,
    Bandwidth,
    DlUserThroughput,
    PsDropCallRate,
    TotalDataVolume,
    Latitude,
    Longitude,
    Azimuth,
    SectorRange,
    SectorAbh,
    SectorMTilt,
    SectorETilt,
    SectorHbw,
    SectorDlRsBoost,
    SectorPmax,
    SectorR1,
    SectorR2,
    SectorR3,
    WCell,
    SitePreference,
    MacroIbs,
    OnairDate,
    SiteStatus,
    Availability
}

public sealed record KmlFieldDefinition(
    KmlFieldKey Key,
    string Label,
    bool Required,
    string Description,
    IReadOnlyList<string> Aliases
);

public static class KmlDefinitions
{
    private static readonly Regex SpectrumRegex = new(
        @"(\d+(?:\.\d+)?)",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);

    public static IReadOnlyList<KmlFieldDefinition> FieldDefinitions { get; } = new[]
    {
        new KmlFieldDefinition(KmlFieldKey.CellName, "cellname", true, "Placemark name shown in Google Earth.", ["Cell Name", "CELLNAME"]),
        new KmlFieldDefinition(KmlFieldKey.CellId, "cellid", true, "Unique cell identifier for descriptions and traceability.", ["Cell ID", "CELLID"]),
        new KmlFieldDefinition(KmlFieldKey.SiteId, "siteid", true, "Logical site identifier.", ["Site ID", "SITEID"]),
        new KmlFieldDefinition(KmlFieldKey.UniqueId, "UNIQUE_ID", false, "Snapshot-unique row identifier if present.", ["CI", "Unique ID"]),
        new KmlFieldDefinition(KmlFieldKey.PhysicalSiteId, "Physical_Site_Id", false, "Field engineering site code.", ["SITE_NAME", "Physical Site Id", "Physical Site ID"]),
        new KmlFieldDefinition(KmlFieldKey.Zone, "ZONE", false, "Regional grouping used in descriptions.", ["REGION", "Zone"]),
        new KmlFieldDefinition(KmlFieldKey.Town, "Town", false, "Town or locality.", ["Town", "TOWN"]),
        new KmlFieldDefinition(KmlFieldKey.County, "County", false, "County field if available.", ["County", "COUNTY"]),
        new KmlFieldDefinition(KmlFieldKey.Vendor, "VENDOR", false, "OEM used for styling and descriptions.", ["Vendor"]),
        new KmlFieldDefinition(KmlFieldKey.Foe, "FOE", false, "Field owner or RF engineer.", ["FOE / Engineer", "RFEngineer", "Engineer"]),
        new KmlFieldDefinition(KmlFieldKey.MimoConfig, "MIMO_CONFIG", false, "MIMO configuration shown in descriptions.", ["MIMO Config"]),
        new KmlFieldDefinition(KmlFieldKey.Carriers, "Carriers", false, "Carrier count / description.", ["Carrier_Count"]),
        new KmlFieldDefinition(KmlFieldKey.Spectrum, "Spectrum", true, "Band value used to split output files.", ["Spectrum", "Band", "Frequency"]),
        new KmlFieldDefinition(KmlFieldKey.Bandwidth, "Bandwidth", false, "Carrier bandwidth string.", ["Bandwidth", "BW_MHz"]),
        new KmlFieldDefinition(KmlFieldKey.DlUserThroughput, "DL_User_throughput", false, "Used for point styling and descriptions.", ["Average_DL_PDCP_Throughput", "DL Throughput"]),
        new KmlFieldDefinition(KmlFieldKey.PsDropCallRate, "PS_Drop_Call_Rate", false, "Shown in descriptions.", ["PS Drop Call Rate"]),
        new KmlFieldDefinition(KmlFieldKey.TotalDataVolume, "Total_Data_Volume", false, "Shown in descriptions.", ["Total Data Volume"]),
        new KmlFieldDefinition(KmlFieldKey.Latitude, "LATITUDE", true, "Point and sector center latitude.", ["Latitude", "lat", "LAT"]),
        new KmlFieldDefinition(KmlFieldKey.Longitude, "LONGITUDE", true, "Point and sector center longitude.", ["Longitude", "lon", "lng", "LONG"]),
        new KmlFieldDefinition(KmlFieldKey.Azimuth, "Sec-Azmuth", false, "Bearing used to draw sector polygons.", ["AZMUTH", "Azimuth"]),
        new KmlFieldDefinition(KmlFieldKey.SectorRange, "Sec-Range", false, "Sector radius in meters.", ["Sector_Range", "Range"]),
        new KmlFieldDefinition(KmlFieldKey.SectorAbh, "ABH", false, "Antenna base height.", ["ABH", "Sector_ABH"]),
        new KmlFieldDefinition(KmlFieldKey.SectorMTilt, "M Tilt", false, "Mechanical tilt.", ["M Tilt", "Sector_MTilt"]),
        new KmlFieldDefinition(KmlFieldKey.SectorETilt, "E Tilt", false, "Electrical tilt.", ["E Tilt", "Sector_ETilt"]),
        new KmlFieldDefinition(KmlFieldKey.SectorHbw, "BW", false, "Horizontal beamwidth used for polygon spread.", ["Horizontal Beamwidth", "Sector_HBW", "HBW"]),
        new KmlFieldDefinition(KmlFieldKey.SectorDlRsBoost, "dlRsBoost", false, "Downlink RS boost value.", ["dlRsBoost", "Sector_dlRsBoost"]),
        new KmlFieldDefinition(KmlFieldKey.SectorPmax, "PMax(W)", false, "Maximum transmit power.", ["PMax", "Sector_PMax"]),
        new KmlFieldDefinition(KmlFieldKey.SectorR1, "inner", false, "Optional first coverage bucket.", ["Inner Radius", "Sector_R1"]),
        new KmlFieldDefinition(KmlFieldKey.SectorR2, "outer", false, "Optional second coverage bucket.", ["Outer Radius", "Sector_R2"]),
        new KmlFieldDefinition(KmlFieldKey.SectorR3, "Sector_R3", false, "Optional third coverage bucket.", ["Outer Bucket 3"]),
        new KmlFieldDefinition(KmlFieldKey.WCell, "period_start_time", false, "Period start time or WCell identifier.", ["WCell", "WCell / Period"]),
        new KmlFieldDefinition(KmlFieldKey.SitePreference, "Site_Prefence", false, "Site preference classification.", ["Site Preference", "Site_Preference"]),
        new KmlFieldDefinition(KmlFieldKey.MacroIbs, "Macro_IBS", false, "Macro or IBS classification.", ["Macro / IBS"]),
        new KmlFieldDefinition(KmlFieldKey.OnairDate, "ONAIR_DATE", false, "Date the site went on air.", ["On Air Date", "On-Air Date"]),
        new KmlFieldDefinition(KmlFieldKey.SiteStatus, "SITE_STATUS", false, "Current status of the site.", ["Site Status"]),
        new KmlFieldDefinition(KmlFieldKey.Availability, "RNA", false, "Network availability percentage.", ["Availability", "Availability (RNA)", "na_4g"]),
    };

    private static readonly IReadOnlyDictionary<string, KmlFieldDefinition> DefinitionsByLabelInternal =
        FieldDefinitions.ToDictionary(static definition => definition.Label, StringComparer.Ordinal);

    private static readonly HashSet<string> DefinedTargetLabelKeys =
        FieldDefinitions
            .Select(static definition => definition.Label)
            .Select(NormalizeHeaderKey)
            .ToHashSet(StringComparer.Ordinal);

    public static IReadOnlyDictionary<string, KmlFieldDefinition> DefinitionsByLabel => DefinitionsByLabelInternal;

    public static Dictionary<KmlFieldKey, string?> CreateEmptyMapping()
    {
        var mapping = new Dictionary<KmlFieldKey, string?>(FieldDefinitions.Count);
        foreach (var definition in FieldDefinitions)
        {
            mapping[definition.Key] = null;
        }

        return mapping;
    }

    public static bool IsDefinedTargetLabel(string header)
    {
        if (string.IsNullOrWhiteSpace(header))
        {
            return false;
        }

        return DefinedTargetLabelKeys.Contains(NormalizeHeaderKey(header));
    }

    public static Dictionary<KmlFieldKey, string?> SuggestMapping(IReadOnlyList<string> headers)
    {
        var normalizedHeaders = headers
            .Select(header => header.Trim())
            .Where(header => !string.IsNullOrWhiteSpace(header))
            .ToArray();

        var lookup = new Dictionary<string, string>(StringComparer.Ordinal);
        foreach (var header in normalizedHeaders)
        {
            var normalizedKey = NormalizeHeaderKey(header);
            if (!lookup.ContainsKey(normalizedKey))
            {
                lookup[normalizedKey] = header;
            }
        }

        var mapping = CreateEmptyMapping();
        foreach (var definition in FieldDefinitions)
        {
            foreach (var alias in definition.Aliases.Prepend(definition.Label))
            {
                var normalizedAlias = NormalizeHeaderKey(alias);
                if (!lookup.TryGetValue(normalizedAlias, out var match))
                {
                    continue;
                }

                mapping[definition.Key] = match;
                break;
            }
        }

        return mapping;
    }

    private static string NormalizeHeaderKey(string value)
    {
        return Regex.Replace(
            value.Trim(),
            @"[^A-Za-z0-9]+",
            string.Empty,
            RegexOptions.CultureInvariant)
            .ToUpperInvariant();
    }

    public static IReadOnlyList<KmlFieldDefinition> GetMissingRequiredFields(IReadOnlyDictionary<KmlFieldKey, string?> mapping)
    {
        return FieldDefinitions
            .Where(definition => definition.Required && string.IsNullOrWhiteSpace(mapping.GetValueOrDefault(definition.Key)))
            .ToArray();
    }

    public static string? NormalizeSpectrum(object? value)
    {
        if (value is null)
        {
            return null;
        }

        var text = Convert.ToString(value, CultureInfo.InvariantCulture)?.Trim();
        if (string.IsNullOrWhiteSpace(text))
        {
            return null;
        }

        var match = SpectrumRegex.Match(text);
        return match.Success ? match.Groups[1].Value : text;
    }

    public static string FormatBytes(long bytes)
    {
        if (bytes < 1024)
        {
            return $"{bytes} B";
        }

        if (bytes < 1024 * 1024)
        {
            return $"{bytes / 1024d:0.0} KB";
        }

        return $"{bytes / (1024d * 1024d):0.0} MB";
    }
}
