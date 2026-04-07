using System.Collections.Generic;
using CommunityToolkit.Mvvm.ComponentModel;
using primeagen.Models.Kml;

namespace primeagen.ViewModels;

public partial class FieldMappingViewModel : ViewModelBase
{
    public KmlFieldKey Key { get; }

    [ObservableProperty]
    private string _targetField;

    [ObservableProperty]
    private bool _isRequired;

    [ObservableProperty]
    private string _description;

    [ObservableProperty]
    private IReadOnlyList<string> _availableSourceColumns = [];

    [ObservableProperty]
    private string? _selectedSourceColumn;

    [ObservableProperty]
    private string _sampleValue = string.Empty;

    public FieldMappingViewModel(
        KmlFieldKey key,
        string targetField,
        string description,
        bool isRequired,
        IReadOnlyList<string> availableSourceColumns)
    {
        Key = key;
        TargetField = targetField;
        Description = description;
        IsRequired = isRequired;
        AvailableSourceColumns = availableSourceColumns;
    }
}
