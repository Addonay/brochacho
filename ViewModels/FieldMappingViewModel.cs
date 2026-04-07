using System;
using System.Collections.Generic;
using System.Linq;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using primeagen.Models.Kml;

namespace primeagen.ViewModels;

public partial class FieldMappingViewModel : ViewModelBase
{
    private readonly IReadOnlyDictionary<string, KmlFieldDefinition> _definitionsByLabel;
    private bool _synchronizingSearchText;

    public string SourceColumn { get; }

    public int OriginalOrder { get; }

    [ObservableProperty]
    private string _sampleValue = string.Empty;

    [ObservableProperty]
    private IReadOnlyList<string> _availableTargetFields = [];

    [ObservableProperty]
    private string? _selectedTargetField;

    [ObservableProperty]
    private string _searchText = string.Empty;

    public bool HasSelectedTargetField => !string.IsNullOrWhiteSpace(SelectedTargetField);

    public bool IsMappedToRequiredField => SelectedTargetDefinition?.Required == true;

    public KmlFieldKey? SelectedTargetKey => SelectedTargetDefinition?.Key;

    public string SelectedTargetDescription => SelectedTargetDefinition?.Description ?? "Not used in the generated KML.";

    public FieldMappingViewModel(
        string sourceColumn,
        int originalOrder,
        string sampleValue,
        IReadOnlyList<string> availableTargetFields,
        IReadOnlyDictionary<string, KmlFieldDefinition> definitionsByLabel)
    {
        SourceColumn = sourceColumn;
        OriginalOrder = originalOrder;
        SampleValue = sampleValue;
        AvailableTargetFields = availableTargetFields;
        _definitionsByLabel = definitionsByLabel;
    }

    private KmlFieldDefinition? SelectedTargetDefinition
    {
        get
        {
            if (string.IsNullOrWhiteSpace(SelectedTargetField))
            {
                return null;
            }

            return _definitionsByLabel.TryGetValue(SelectedTargetField, out var definition)
                ? definition
                : null;
        }
    }

    partial void OnSelectedTargetFieldChanged(string? value)
    {
        if (_synchronizingSearchText)
        {
            return;
        }

        _synchronizingSearchText = true;
        SearchText = value ?? string.Empty;
        _synchronizingSearchText = false;
        OnPropertyChanged(nameof(HasSelectedTargetField));
        OnPropertyChanged(nameof(IsMappedToRequiredField));
        OnPropertyChanged(nameof(SelectedTargetKey));
        OnPropertyChanged(nameof(SelectedTargetDescription));
    }

    partial void OnSearchTextChanged(string value)
    {
        if (_synchronizingSearchText)
        {
            return;
        }

        if (string.IsNullOrWhiteSpace(value))
        {
            if (string.IsNullOrWhiteSpace(SelectedTargetField))
            {
                return;
            }

            _synchronizingSearchText = true;
            SearchText = SelectedTargetField!;
            _synchronizingSearchText = false;
            return;
        }

        var exactMatch = AvailableTargetFields.FirstOrDefault(field =>
            string.Equals(field, value, StringComparison.OrdinalIgnoreCase));

        if (exactMatch is null)
        {
            return;
        }

        _synchronizingSearchText = true;
        SelectedTargetField = exactMatch;
        SearchText = exactMatch;
        _synchronizingSearchText = false;
    }

    [RelayCommand]
    private void ClearMapping()
    {
        _synchronizingSearchText = true;
        SelectedTargetField = null;
        SearchText = string.Empty;
        _synchronizingSearchText = false;
        OnPropertyChanged(nameof(HasSelectedTargetField));
        OnPropertyChanged(nameof(IsMappedToRequiredField));
        OnPropertyChanged(nameof(SelectedTargetKey));
        OnPropertyChanged(nameof(SelectedTargetDescription));
    }
}
