using System.Collections.Generic;

namespace primeagen.Models;

public class KmlFieldDefinition
{
    public string Key { get; set; }
    public string Label { get; set; }
    public bool IsRequired { get; set; }
    public string Description { get; set; }
    public List<string> Aliases { get; set; }

    public KmlFieldDefinition(string key, string label, bool isRequired, string description, List<string> aliases)
    {
        Key = key;
        Label = label;
        IsRequired = isRequired;
        Description = description;
        Aliases = aliases;
    }
}
