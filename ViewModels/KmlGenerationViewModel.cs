using System;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.ComponentModel;
using System.IO;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using Avalonia.Platform.Storage;
using Avalonia.Threading;
using CommunityToolkit.Mvvm.ComponentModel;
using CommunityToolkit.Mvvm.Input;
using primeagen.Models.Kml;
using primeagen.Services;

namespace primeagen.ViewModels;

public partial class KmlGenerationViewModel : ViewModelBase
{
    public enum GenerationStep
    {
        Upload,
        Mapping,
        Generating,
        Results
    }

    private readonly KmlWorkbookProcessor _processor = new();
    private readonly DispatcherTimer _elapsedTimer;
    private readonly System.Diagnostics.Stopwatch _stopwatch = new();
    private bool _synchronizingFieldMappings;
    private List<FieldMappingViewModel> _allFieldMappings = [];

    private IStorageFile? _selectedFile;
    private KmlWorkbookInspection? _inspection;
    private byte[]? _generatedOutput;
    private KmlOutputKind _generatedOutputKind = KmlOutputKind.ZipArchive;

    [ObservableProperty]
    private GenerationStep _currentStep = GenerationStep.Upload;

    [ObservableProperty]
    private bool _isUploadStep = true;

    [ObservableProperty]
    private bool _isMappingStep;

    [ObservableProperty]
    private bool _isGeneratingStep;

    [ObservableProperty]
    private bool _isResultsStep;

    [ObservableProperty]
    private bool _isBusy;

    [ObservableProperty]
    private string? _selectedFileName;

    [ObservableProperty]
    private string? _selectedFileSize;

    [ObservableProperty]
    private bool _hasSelectedFile;

    [ObservableProperty]
    private ObservableCollection<FieldMappingViewModel> _fieldMappings = [];

    [ObservableProperty]
    private int _totalRows;

    [ObservableProperty]
    private int _mappedFieldCount;

    [ObservableProperty]
    private int _missingRequiredFieldCount;

    [ObservableProperty]
    private string _mappingStatusMessage = "Select a workbook to inspect its columns.";

    [ObservableProperty]
    private int _progressValue;

    [ObservableProperty]
    private string _progressStatus = "KML engine idle.";

    [ObservableProperty]
    private string _progressPhaseDisplay = "Awaiting generation";

    [ObservableProperty]
    private string _progressDetail = "0 / 0";

    [ObservableProperty]
    private string _currentSpectrumDisplay = "Spectrum grouping will appear here.";

    [ObservableProperty]
    private string _elapsedSecondsDisplay = "0.0s";

    [ObservableProperty]
    private string _processingDurationDisplay = "0.00 seconds";

    [ObservableProperty]
    private string _generatedOutputName = "network-kml.zip";

    [ObservableProperty]
    private string? _resultFileSize;

    [ObservableProperty]
    private ObservableCollection<KmlGeneratedFileResult> _generatedFiles = [];

    [ObservableProperty]
    private int _generatedFileCount;

    [ObservableProperty]
    private int _pointOnlyRows;

    [ObservableProperty]
    private int _skippedRows;

    [ObservableProperty]
    private string? _warningsSummary;

    [ObservableProperty]
    private string? _errorMessage;

    [ObservableProperty]
    private bool _splitFiles = true;

    [ObservableProperty]
    private string _mappingSearchQuery = string.Empty;

    public int TotalTargetFieldCount => KmlDefinitions.FieldDefinitions.Count;

    public int TotalSourceColumnCount => _allFieldMappings.Count;

    public bool HasMappingSearchQuery => !string.IsNullOrWhiteSpace(MappingSearchQuery);

    public bool HasWarnings => !string.IsNullOrWhiteSpace(WarningsSummary);

    public bool HasError => !string.IsNullOrWhiteSpace(ErrorMessage);

    public string SplitFilesSummary => SplitFiles
        ? "Export one KML per spectrum and package them together."
        : "Export one legacy-compatible KML file.";

    public string SaveOutputButtonText => SplitFiles ? "DOWNLOAD_ZIP" : "DOWNLOAD_KML";

    public string ResultHeadline => SplitFiles ? "ARCHIVE_READY" : "KML_READY";

    public string ResultSizeLabel => SplitFiles ? "ARCHIVE_SIZE" : "FILE_SIZE";

    public KmlGenerationViewModel()
    {
        Encoding.RegisterProvider(CodePagesEncodingProvider.Instance);

        _elapsedTimer = new DispatcherTimer
        {
            Interval = TimeSpan.FromMilliseconds(100),
        };
        _elapsedTimer.Tick += (_, _) => ElapsedSecondsDisplay = $"{_stopwatch.Elapsed.TotalSeconds:F1}s";

        UpdateStepVisibility();
        RefreshMappingState();
        ResetGeneratedOutput();
    }

    partial void OnCurrentStepChanged(GenerationStep value)
    {
        UpdateStepVisibility();
    }

    partial void OnIsBusyChanged(bool value)
    {
        NotifyCommandStates();
    }

    partial void OnWarningsSummaryChanged(string? value)
    {
        OnPropertyChanged(nameof(HasWarnings));
    }

    partial void OnErrorMessageChanged(string? value)
    {
        OnPropertyChanged(nameof(HasError));
    }

    partial void OnSplitFilesChanged(bool value)
    {
        UpdateSuggestedOutputName();
        OnPropertyChanged(nameof(SplitFilesSummary));
        OnPropertyChanged(nameof(SaveOutputButtonText));
        OnPropertyChanged(nameof(ResultHeadline));
        OnPropertyChanged(nameof(ResultSizeLabel));
    }

    partial void OnMappingSearchQueryChanged(string value)
    {
        OnPropertyChanged(nameof(HasMappingSearchQuery));
        ApplyFieldMappingView();
    }

    public Task FileSelectedAsync(IStorageFile file, string fileSize)
    {
        ClearError();
        ResetGeneratedOutput();
        ResetFieldMappings();

        _selectedFile = file;
        _inspection = null;

        SelectedFileName = file.Name;
        SelectedFileSize = fileSize;
        UpdateSuggestedOutputName();
        HasSelectedFile = true;
        TotalRows = 0;
        CurrentStep = GenerationStep.Upload;
        MappingStatusMessage = "Inspect the workbook headers to configure the KML field mappings.";
        NotifyCommandStates();
        return Task.CompletedTask;
    }

    [RelayCommand(CanExecute = nameof(CanClearFile))]
    private void ClearFile()
    {
        ClearError();
        StopTiming();

        _selectedFile = null;
        _inspection = null;
        _generatedOutput = null;

        SelectedFileName = null;
        SelectedFileSize = null;
        HasSelectedFile = false;
        TotalRows = 0;

        ResetFieldMappings();
        ResetGeneratedOutput();

        CurrentStep = GenerationStep.Upload;
        MappingStatusMessage = "Select a workbook to inspect its columns.";
        NotifyCommandStates();
    }

    [RelayCommand(CanExecute = nameof(CanContinueToMapping))]
    private async Task ContinueToMapping()
    {
        if (_selectedFile is null)
        {
            return;
        }

        ClearError();
        IsBusy = true;
        ProgressStatus = "Reading workbook...";
        ProgressValue = 0;

        try
        {
            var file = _selectedFile;
            var progressReporter = new Progress<KmlGenerationProgress>(HandleProgress);
            var inspection = await Task.Run(async () =>
            {
                await using var stream = await file.OpenReadAsync();
                return _processor.Inspect(stream, file.Name, progressReporter);
            });

            if (inspection.Headers.Count == 0)
            {
                throw new InvalidOperationException("The first sheet does not contain a usable header row.");
            }

            _inspection = inspection;
            TotalRows = inspection.RowCount;
            BuildFieldMappings(inspection);
            CurrentStep = GenerationStep.Mapping;
        }
        catch (Exception ex)
        {
            ErrorMessage = ex.Message;
        }
        finally
        {
            IsBusy = false;
        }
    }

    [RelayCommand(CanExecute = nameof(CanBackToUpload))]
    private void BackToUpload()
    {
        ClearError();
        CurrentStep = GenerationStep.Upload;
    }

    [RelayCommand(CanExecute = nameof(CanGenerateKml))]
    private async Task GenerateKml()
    {
        if (_selectedFile is null || _inspection is null)
        {
            return;
        }

        var mapping = BuildMappingDictionary();
        var missingRequired = KmlDefinitions.GetMissingRequiredFields(mapping);
        if (missingRequired.Count > 0)
        {
            ErrorMessage = $"Map the required fields before generating: {string.Join(", ", missingRequired.Select(field => field.Label))}.";
            return;
        }

        ClearError();
        ResetGeneratedOutput();
        ProgressStatus = "Launching workbook pipeline...";
        ProgressPhaseDisplay = "Initializing";
        ProgressDetail = $"0 / {Math.Max(_inspection.RowCount, 0):N0}";
        CurrentSpectrumDisplay = SplitFiles ? "Preparing spectrum grouping." : "Preparing legacy single-file export.";
        CurrentStep = GenerationStep.Generating;
        StartTiming();
        IsBusy = true;

        try
        {
            var file = _selectedFile;
            var progressReporter = new Progress<KmlGenerationProgress>(HandleProgress);
            var result = await Task.Run(async () =>
            {
                await using var stream = await file.OpenReadAsync();
                return _processor.Generate(
                    stream,
                    file.Name,
                    mapping,
                    _inspection.RowCount,
                    new KmlGenerationOptions(SplitFiles),
                    progressReporter);
            });

            var elapsed = StopTiming();
            _generatedOutput = result.OutputBytes;
            _generatedOutputKind = result.OutputKind;
            GeneratedOutputName = result.OutputName;
            ResultFileSize = KmlDefinitions.FormatBytes(result.OutputBytes.LongLength);
            TotalRows = result.TotalRows;
            PointOnlyRows = result.PointOnlyRows;
            SkippedRows = result.SkippedRows;
            GeneratedFiles = new ObservableCollection<KmlGeneratedFileResult>(result.Files);
            GeneratedFileCount = result.Files.Count;
            WarningsSummary = result.Warnings.Count > 0
                ? string.Join(Environment.NewLine, result.Warnings.Select(warning => $"- {warning}"))
                : null;
            ProgressValue = 100;
            ProgressStatus = result.OutputKind == KmlOutputKind.ZipArchive
                ? "Archive generated successfully."
                : "KML file generated successfully.";
            ProgressPhaseDisplay = "Completed";
            ProgressDetail = $"{result.TotalRows:N0} rows processed";
            CurrentSpectrumDisplay = result.OutputKind == KmlOutputKind.ZipArchive
                ? result.Files.Count > 0
                    ? $"{result.Files.Count} spectrum-specific KML files generated."
                    : "No valid KML files were generated from the workbook."
                : "Single legacy-compatible KML file generated.";
            ProcessingDurationDisplay = $"{elapsed.TotalSeconds:F2} seconds";
            CurrentStep = GenerationStep.Results;
        }
        catch (Exception ex)
        {
            StopTiming();
            ErrorMessage = ex.Message;
            CurrentStep = GenerationStep.Mapping;
        }
        finally
        {
            IsBusy = false;
        }
    }

    [RelayCommand(CanExecute = nameof(CanStartNewSession))]
    private void StartNewSession()
    {
        ClearFile();
    }

    [RelayCommand]
    private void ClearMappingSearch()
    {
        MappingSearchQuery = string.Empty;
    }

    public async Task SaveOutputAsync(IStorageProvider storageProvider)
    {
        if (_generatedOutput is null)
        {
            return;
        }

        var isArchive = _generatedOutputKind == KmlOutputKind.ZipArchive;
        var file = await storageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = isArchive ? "Save KML Archive" : "Save KML File",
            SuggestedFileName = GeneratedOutputName,
            DefaultExtension = isArchive ? "zip" : "kml",
            FileTypeChoices = isArchive
                ? [new FilePickerFileType("ZIP Archive") { Patterns = ["*.zip"] }]
                : [new FilePickerFileType("KML File") { Patterns = ["*.kml"] }]
        });

        if (file is null)
        {
            return;
        }

        await using var stream = await file.OpenWriteAsync();
        await stream.WriteAsync(_generatedOutput);
    }

    private void UpdateStepVisibility()
    {
        IsUploadStep = CurrentStep == GenerationStep.Upload;
        IsMappingStep = CurrentStep == GenerationStep.Mapping;
        IsGeneratingStep = CurrentStep == GenerationStep.Generating;
        IsResultsStep = CurrentStep == GenerationStep.Results;
    }

    private void BuildFieldMappings(KmlWorkbookInspection inspection)
    {
        ResetFieldMappings();

        var availableTargetFields = BuildAvailableTargetFields(inspection.Headers);
        var definitionsByLabel = KmlDefinitions.DefinitionsByLabel;
        var suggestedTargetsByHeader = new Dictionary<string, KmlFieldDefinition>(StringComparer.Ordinal);
        foreach (var definition in KmlDefinitions.FieldDefinitions)
        {
            var mappedHeader = inspection.SuggestedMapping.GetValueOrDefault(definition.Key);
            if (string.IsNullOrWhiteSpace(mappedHeader))
            {
                continue;
            }

            suggestedTargetsByHeader[mappedHeader] = definition;
        }

        for (var index = 0; index < inspection.Headers.Count; index += 1)
        {
            var header = inspection.Headers[index];
            var suggestedTargetField = suggestedTargetsByHeader.GetValueOrDefault(header)?.Label
                ?? availableTargetFields.FirstOrDefault(target =>
                    string.Equals(target, header, StringComparison.OrdinalIgnoreCase));
            var fieldMapping = new FieldMappingViewModel(
                header,
                index,
                GetSampleValue(inspection, header),
                availableTargetFields,
                definitionsByLabel)
            {
                SelectedTargetField = suggestedTargetField,
            };

            fieldMapping.PropertyChanged += OnFieldMappingChanged;
            _allFieldMappings.Add(fieldMapping);
        }

        ApplyFieldMappingView();
        RefreshMappingState();
    }

    private void ResetFieldMappings()
    {
        foreach (var mapping in _allFieldMappings)
        {
            mapping.PropertyChanged -= OnFieldMappingChanged;
        }

        _allFieldMappings = [];
        FieldMappings = [];
        MappingSearchQuery = string.Empty;
        MappedFieldCount = 0;
        MissingRequiredFieldCount = KmlDefinitions.FieldDefinitions.Count(static definition => definition.Required);
        OnPropertyChanged(nameof(TotalSourceColumnCount));
    }

    private void OnFieldMappingChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName != nameof(FieldMappingViewModel.SelectedTargetField))
        {
            return;
        }

        if (sender is not FieldMappingViewModel mapping)
        {
            return;
        }

        if (_synchronizingFieldMappings)
        {
            RefreshMappingState();
            return;
        }

        try
        {
            _synchronizingFieldMappings = true;
            if (!string.IsNullOrWhiteSpace(mapping.SelectedTargetField))
            {
                foreach (var other in _allFieldMappings)
                {
                    if (ReferenceEquals(other, mapping) ||
                        !string.Equals(other.SelectedTargetField, mapping.SelectedTargetField, StringComparison.OrdinalIgnoreCase))
                    {
                        continue;
                    }

                    other.ClearMappingCommand.Execute(null);
                }
            }
        }
        finally
        {
            _synchronizingFieldMappings = false;
        }

        RefreshMappingState();
        ApplyFieldMappingView();
    }

    private void RefreshMappingState()
    {
        var mapping = BuildMappingDictionary();
        MappedFieldCount = _allFieldMappings.Count(mappingRow => !string.IsNullOrWhiteSpace(mappingRow.SelectedTargetField));
        MissingRequiredFieldCount = KmlDefinitions.GetMissingRequiredFields(mapping).Count;

        MappingStatusMessage = _allFieldMappings.Count switch
        {
            0 => "Inspect the workbook to configure the KML field mappings.",
            _ when MissingRequiredFieldCount == 0 => $"Ready to generate. {MappedFieldCount} of {TotalSourceColumnCount} source columns mapped.",
            _ => $"{MissingRequiredFieldCount} required KML fields still need a source column. {MappedFieldCount} of {TotalSourceColumnCount} source columns mapped."
        };

        OnPropertyChanged(nameof(TotalSourceColumnCount));
        NotifyCommandStates();
    }

    private Dictionary<KmlFieldKey, string?> BuildMappingDictionary()
    {
        var mapping = KmlDefinitions.CreateEmptyMapping();
        foreach (var fieldMapping in _allFieldMappings)
        {
            if (fieldMapping.SelectedTargetKey is not { } key)
            {
                continue;
            }

            mapping[key] = fieldMapping.SourceColumn;
        }

        return mapping;
    }

    private void HandleProgress(KmlGenerationProgress progress)
    {
        ProgressValue = progress.Percent ?? ProgressValue;
        ProgressStatus = progress.Message;
        ProgressPhaseDisplay = progress.Phase switch
        {
            KmlProgressPhase.ReadingHeaders => "Reading Headers",
            KmlProgressPhase.ParsingWorkbook => "Parsing Workbook",
            KmlProgressPhase.NormalizingRows => "Normalizing Rows",
            KmlProgressPhase.BuildingFiles => "Building KML Files",
            KmlProgressPhase.Zipping => "Packaging ZIP",
            _ => "Working"
        };
        ProgressDetail = progress.Total > 0
            ? $"{progress.Completed:N0} / {progress.Total:N0}"
            : $"{progress.Completed:N0}";
        CurrentSpectrumDisplay = string.IsNullOrWhiteSpace(progress.CurrentSpectrum)
            ? SplitFiles ? "Processing all discovered spectrum buckets." : "Building a single legacy-compatible export."
            : $"{progress.CurrentSpectrum} MHz";
    }

    private void StartTiming()
    {
        _stopwatch.Restart();
        ElapsedSecondsDisplay = "0.0s";
        ProcessingDurationDisplay = "0.00 seconds";
        _elapsedTimer.Start();
    }

    private TimeSpan StopTiming()
    {
        _elapsedTimer.Stop();
        _stopwatch.Stop();
        ElapsedSecondsDisplay = $"{_stopwatch.Elapsed.TotalSeconds:F1}s";
        return _stopwatch.Elapsed;
    }

    private void ResetGeneratedOutput()
    {
        StopTiming();
        _stopwatch.Reset();
        ElapsedSecondsDisplay = "0.0s";
        ProcessingDurationDisplay = "0.00 seconds";
        _generatedOutput = null;
        _generatedOutputKind = SplitFiles ? KmlOutputKind.ZipArchive : KmlOutputKind.KmlFile;
        UpdateSuggestedOutputName();
        ResultFileSize = null;
        GeneratedFiles = [];
        GeneratedFileCount = 0;
        PointOnlyRows = 0;
        SkippedRows = 0;
        WarningsSummary = null;
        ProgressValue = 0;
        ProgressStatus = "KML engine idle.";
        ProgressPhaseDisplay = "Awaiting generation";
        ProgressDetail = _inspection is null ? "0 / 0" : $"0 / {Math.Max(_inspection.RowCount, 0):N0}";
        CurrentSpectrumDisplay = SplitFiles ? "Spectrum grouping will appear here." : "Legacy single-file export is armed.";
    }

    private void ClearError()
    {
        ErrorMessage = null;
    }

    private static string GetSampleValue(KmlWorkbookInspection? inspection, string? header)
    {
        if (inspection is null || string.IsNullOrWhiteSpace(header))
        {
            return string.Empty;
        }

        return inspection.SampleValues.GetValueOrDefault(header, string.Empty);
    }

    private void ApplyFieldMappingView()
    {
        if (_allFieldMappings.Count == 0)
        {
            FieldMappings = [];
            return;
        }

        var query = MappingSearchQuery.Trim();
        var filteredMappings = _allFieldMappings
            .Where(mapping => MatchesMappingSearch(mapping, query))
            .OrderBy(static mapping => mapping.HasSelectedTargetField)
            .ThenBy(static mapping => mapping.OriginalOrder)
            .ToArray();

        FieldMappings = new ObservableCollection<FieldMappingViewModel>(filteredMappings);
    }

    private static bool MatchesMappingSearch(FieldMappingViewModel mapping, string query)
    {
        if (string.IsNullOrWhiteSpace(query))
        {
            return true;
        }

        return mapping.SourceColumn.Contains(query, StringComparison.OrdinalIgnoreCase)
            || (!string.IsNullOrWhiteSpace(mapping.SelectedTargetField)
                && mapping.SelectedTargetField.Contains(query, StringComparison.OrdinalIgnoreCase))
            || (!string.IsNullOrWhiteSpace(mapping.SampleValue)
                && mapping.SampleValue.Contains(query, StringComparison.OrdinalIgnoreCase));
    }

    private static IReadOnlyList<string> BuildAvailableTargetFields(IReadOnlyList<string> headers)
    {
        var labels = new List<string>(KmlDefinitions.FieldDefinitions.Count + headers.Count);
        var seen = new HashSet<string>(StringComparer.OrdinalIgnoreCase);

        foreach (var definition in KmlDefinitions.FieldDefinitions)
        {
            if (seen.Add(definition.Label))
            {
                labels.Add(definition.Label);
            }
        }

        foreach (var header in headers)
        {
            if (string.IsNullOrWhiteSpace(header) || KmlDefinitions.IsDefinedTargetLabel(header))
            {
                continue;
            }

            if (seen.Add(header))
            {
                labels.Add(header);
            }
        }

        return labels;
    }

    private void UpdateSuggestedOutputName()
    {
        GeneratedOutputName = _selectedFile is null
            ? (SplitFiles ? "network-kml.zip" : "output.kml")
            : SplitFiles
                ? $"{Path.GetFileNameWithoutExtension(_selectedFile.Name)}-kml.zip"
                : "output.kml";
    }

    private bool CanClearFile() => !IsBusy;

    private bool CanContinueToMapping() => _selectedFile is not null && !IsBusy;

    private bool CanBackToUpload() => !IsBusy;

    private bool CanGenerateKml() => _selectedFile is not null && _inspection is not null && _allFieldMappings.Count > 0 && MissingRequiredFieldCount == 0 && !IsBusy;

    private bool CanStartNewSession() => !IsBusy;

    private void NotifyCommandStates()
    {
        ClearFileCommand.NotifyCanExecuteChanged();
        ContinueToMappingCommand.NotifyCanExecuteChanged();
        BackToUploadCommand.NotifyCanExecuteChanged();
        GenerateKmlCommand.NotifyCanExecuteChanged();
        StartNewSessionCommand.NotifyCanExecuteChanged();
    }
}
