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
        new KmlFieldDefinition(KmlFieldKey.CellName, "Cell Name", true, "Placemark name shown in Google Earth.", ["cellname", "Cell Name", "CELLNAME"]),
        new KmlFieldDefinition(KmlFieldKey.CellId, "Cell ID", true, "Unique cell identifier for descriptions and traceability.", ["cellid", "Cell ID", "CELLID"]),
        new KmlFieldDefinition(KmlFieldKey.SiteId, "Site ID", true, "Logical site identifier.", ["siteid", "Site ID", "SITEID"]),
        new KmlFieldDefinition(KmlFieldKey.UniqueId, "Unique ID", false, "Snapshot-unique row identifier if present.", ["UNIQUE_ID", "CI", "Unique ID"]),
        new KmlFieldDefinition(KmlFieldKey.PhysicalSiteId, "Physical Site ID", false, "Field engineering site code.", ["Physical_Site_Id", "Physical Site Id", "Physical Site ID"]),
        new KmlFieldDefinition(KmlFieldKey.Zone, "Zone", false, "Regional grouping used in descriptions.", ["ZONE", "REGION", "Zone"]),
        new KmlFieldDefinition(KmlFieldKey.Town, "Town", false, "Town or locality.", ["Town", "TOWN"]),
        new KmlFieldDefinition(KmlFieldKey.County, "County", false, "County field if available.", ["County", "COUNTY"]),
        new KmlFieldDefinition(KmlFieldKey.Vendor, "Vendor", false, "OEM used for styling and descriptions.", ["VENDOR", "Vendor"]),
        new KmlFieldDefinition(KmlFieldKey.Foe, "FOE / Engineer", false, "Field owner or RF engineer.", ["FOE", "RFEngineer", "Engineer"]),
        new KmlFieldDefinition(KmlFieldKey.MimoConfig, "MIMO Config", false, "MIMO configuration shown in descriptions.", ["MIMO_CONFIG", "MIMO Config"]),
        new KmlFieldDefinition(KmlFieldKey.Carriers, "Carriers", false, "Carrier count / description.", ["Carriers", "Carrier_Count"]),
        new KmlFieldDefinition(KmlFieldKey.Spectrum, "Spectrum", true, "Band value used to split output files.", ["Spectrum", "Band", "Frequency"]),
        new KmlFieldDefinition(KmlFieldKey.Bandwidth, "Bandwidth", false, "Carrier bandwidth string.", ["Bandwidth", "BW_MHz"]),
        new KmlFieldDefinition(KmlFieldKey.DlUserThroughput, "DL User Throughput", false, "Used for point styling and descriptions.", ["DL_User_throughput", "Average_DL_PDCP_Throughput", "DL Throughput"]),
        new KmlFieldDefinition(KmlFieldKey.PsDropCallRate, "PS Drop Call Rate", false, "Shown in descriptions.", ["PS_Drop_Call_Rate", "PS Drop Call Rate"]),
        new KmlFieldDefinition(KmlFieldKey.TotalDataVolume, "Total Data Volume", false, "Shown in descriptions.", ["Total_Data_Volume", "Total Data Volume"]),
        new KmlFieldDefinition(KmlFieldKey.Latitude, "Latitude", true, "Point and sector center latitude.", ["LATITUDE", "Latitude", "lat", "LAT"]),
        new KmlFieldDefinition(KmlFieldKey.Longitude, "Longitude", true, "Point and sector center longitude.", ["LONGITUDE", "Longitude", "lon", "lng", "LONG"]),
        new KmlFieldDefinition(KmlFieldKey.Azimuth, "Sector Azimuth", false, "Bearing used to draw sector polygons.", ["Sec-Azmuth", "AZMUTH", "Azimuth"]),
        new KmlFieldDefinition(KmlFieldKey.SectorRange, "Sector Range", false, "Sector radius in meters.", ["Sec-Range", "Sector_Range", "Range"]),
        new KmlFieldDefinition(KmlFieldKey.SectorAbh, "ABH", false, "Antenna base height.", ["ABH", "Sector_ABH"]),
        new KmlFieldDefinition(KmlFieldKey.SectorMTilt, "M Tilt", false, "Mechanical tilt.", ["M Tilt", "Sector_MTilt"]),
        new KmlFieldDefinition(KmlFieldKey.SectorETilt, "E Tilt", false, "Electrical tilt.", ["E Tilt", "Sector_ETilt"]),
        new KmlFieldDefinition(KmlFieldKey.SectorHbw, "Horizontal Beamwidth", false, "Horizontal beamwidth used for polygon spread.", ["BW", "Sector_HBW", "HBW"]),
        new KmlFieldDefinition(KmlFieldKey.SectorDlRsBoost, "dlRsBoost", false, "Downlink RS boost value.", ["dlRsBoost", "Sector_dlRsBoost"]),
        new KmlFieldDefinition(KmlFieldKey.SectorPmax, "PMax", false, "Maximum transmit power.", ["PMax(W)", "Sector_PMax"]),
        new KmlFieldDefinition(KmlFieldKey.SectorR1, "Inner Radius", false, "Optional first coverage bucket.", ["inner", "Sector_R1"]),
        new KmlFieldDefinition(KmlFieldKey.SectorR2, "Outer Radius", false, "Optional second coverage bucket.", ["outer", "Sector_R2"]),
        new KmlFieldDefinition(KmlFieldKey.SectorR3, "Outer Bucket 3", false, "Optional third coverage bucket.", ["Sector_R3"]),
        new KmlFieldDefinition(KmlFieldKey.WCell, "WCell / Period", false, "Period start time or WCell identifier.", ["WCell", "period_start_time"]),
        new KmlFieldDefinition(KmlFieldKey.SitePreference, "Site Preference", false, "Site preference classification.", ["Site_Prefence", "Site_Preference"]),
        new KmlFieldDefinition(KmlFieldKey.MacroIbs, "Macro / IBS", false, "Macro or IBS classification.", ["Macro_IBS"]),
        new KmlFieldDefinition(KmlFieldKey.OnairDate, "On-Air Date", false, "Date the site went on air.", ["ONAIR_DATE", "On Air Date"]),
        new KmlFieldDefinition(KmlFieldKey.SiteStatus, "Site Status", false, "Current status of the site.", ["SITE_STATUS", "Site Status"]),
        new KmlFieldDefinition(KmlFieldKey.Availability, "Availability (RNA)", false, "Network availability percentage.", ["Availability", "RNA", "na_4g"]),
    };

    public static Dictionary<KmlFieldKey, string?> CreateEmptyMapping()
    {
        var mapping = new Dictionary<KmlFieldKey, string?>(FieldDefinitions.Count);
        foreach (var definition in FieldDefinitions)
        {
            mapping[definition.Key] = null;
        }

        return mapping;
    }

    public static Dictionary<KmlFieldKey, string?> SuggestMapping(IReadOnlyList<string> headers)
    {
        var normalizedHeaders = headers
            .Select(header => header.Trim())
            .Where(header => !string.IsNullOrWhiteSpace(header))
            .ToArray();

        var lookup = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);
        foreach (var header in normalizedHeaders)
        {
            lookup[header] = header;
        }

        var mapping = CreateEmptyMapping();
        foreach (var definition in FieldDefinitions)
        {
            foreach (var alias in definition.Aliases)
            {
                if (!lookup.TryGetValue(alias.Trim(), out var match))
                {
                    continue;
                }

                mapping[definition.Key] = match;
                break;
            }
        }

        return mapping;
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
