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

    private IStorageFile? _selectedFile;
    private KmlWorkbookInspection? _inspection;
    private byte[]? _generatedArchive;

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
    private string _generatedArchiveName = "network-kml.zip";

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

    public bool HasWarnings => !string.IsNullOrWhiteSpace(WarningsSummary);

    public bool HasError => !string.IsNullOrWhiteSpace(ErrorMessage);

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

    public Task FileSelectedAsync(IStorageFile file, string fileSize)
    {
        ClearError();
        ResetGeneratedOutput();
        ResetFieldMappings();

        _selectedFile = file;
        _inspection = null;

        SelectedFileName = file.Name;
        SelectedFileSize = fileSize;
        GeneratedArchiveName = $"{Path.GetFileNameWithoutExtension(file.Name)}-kml.zip";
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
        _generatedArchive = null;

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
        CurrentSpectrumDisplay = "Preparing spectrum grouping.";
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
                return _processor.Generate(stream, file.Name, mapping, _inspection.RowCount, progressReporter);
            });

            var elapsed = StopTiming();
            _generatedArchive = result.ArchiveBytes;
            GeneratedArchiveName = result.ArchiveName;
            ResultFileSize = KmlDefinitions.FormatBytes(result.ArchiveBytes.LongLength);
            TotalRows = result.TotalRows;
            PointOnlyRows = result.PointOnlyRows;
            SkippedRows = result.SkippedRows;
            GeneratedFiles = new ObservableCollection<KmlGeneratedFileResult>(result.Files);
            GeneratedFileCount = result.Files.Count;
            WarningsSummary = result.Warnings.Count > 0
                ? string.Join(Environment.NewLine, result.Warnings.Select(warning => $"- {warning}"))
                : null;
            ProgressValue = 100;
            ProgressStatus = "Archive generated successfully.";
            ProgressPhaseDisplay = "Completed";
            ProgressDetail = $"{result.TotalRows:N0} rows processed";
            CurrentSpectrumDisplay = result.Files.Count > 0
                ? $"{result.Files.Count} spectrum-specific KML files generated."
                : "No valid KML files were generated from the workbook.";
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

    public async Task SaveArchiveAsync(IStorageProvider storageProvider)
    {
        if (_generatedArchive is null)
        {
            return;
        }

        var file = await storageProvider.SaveFilePickerAsync(new FilePickerSaveOptions
        {
            Title = "Save KML Archive",
            SuggestedFileName = GeneratedArchiveName,
            DefaultExtension = "zip",
            FileTypeChoices =
            [
                new FilePickerFileType("ZIP Archive")
                {
                    Patterns = ["*.zip"]
                }
            ]
        });

        if (file is null)
        {
            return;
        }

        await using var stream = await file.OpenWriteAsync();
        await stream.WriteAsync(_generatedArchive);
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

        foreach (var definition in KmlDefinitions.FieldDefinitions)
        {
            var mapping = inspection.SuggestedMapping.GetValueOrDefault(definition.Key);
            var fieldMapping = new FieldMappingViewModel(
                definition.Key,
                definition.Label,
                definition.Description,
                definition.Required,
                inspection.Headers)
            {
                SelectedSourceColumn = mapping,
                SampleValue = GetSampleValue(inspection, mapping),
            };

            fieldMapping.PropertyChanged += OnFieldMappingChanged;
            FieldMappings.Add(fieldMapping);
        }

        RefreshMappingState();
    }

    private void ResetFieldMappings()
    {
        foreach (var mapping in FieldMappings)
        {
            mapping.PropertyChanged -= OnFieldMappingChanged;
        }

        FieldMappings = [];
        MappedFieldCount = 0;
        MissingRequiredFieldCount = KmlDefinitions.FieldDefinitions.Count(definition => definition.Required);
    }

    private void OnFieldMappingChanged(object? sender, PropertyChangedEventArgs e)
    {
        if (e.PropertyName != nameof(FieldMappingViewModel.SelectedSourceColumn))
        {
            return;
        }

        if (sender is FieldMappingViewModel mapping)
        {
            mapping.SampleValue = GetSampleValue(_inspection, mapping.SelectedSourceColumn);
        }

        RefreshMappingState();
    }

    private void RefreshMappingState()
    {
        MappedFieldCount = FieldMappings.Count(mapping => !string.IsNullOrWhiteSpace(mapping.SelectedSourceColumn));
        MissingRequiredFieldCount = FieldMappings.Count(mapping => mapping.IsRequired && string.IsNullOrWhiteSpace(mapping.SelectedSourceColumn));

        MappingStatusMessage = FieldMappings.Count switch
        {
            0 => "Inspect the workbook to configure the KML field mappings.",
            _ when MissingRequiredFieldCount == 0 => $"Ready to generate. {MappedFieldCount} of {FieldMappings.Count} fields mapped.",
            _ => $"{MissingRequiredFieldCount} required fields still need a source column."
        };

        NotifyCommandStates();
    }

    private Dictionary<KmlFieldKey, string?> BuildMappingDictionary()
    {
        var mapping = KmlDefinitions.CreateEmptyMapping();
        foreach (var fieldMapping in FieldMappings)
        {
            mapping[fieldMapping.Key] = fieldMapping.SelectedSourceColumn;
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
            ? "Processing all discovered spectrum buckets."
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
        _generatedArchive = null;
        GeneratedArchiveName = _selectedFile is null
            ? "network-kml.zip"
            : $"{Path.GetFileNameWithoutExtension(_selectedFile.Name)}-kml.zip";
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
        CurrentSpectrumDisplay = "Spectrum grouping will appear here.";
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

    private bool CanClearFile() => !IsBusy;

    private bool CanContinueToMapping() => _selectedFile is not null && !IsBusy;

    private bool CanBackToUpload() => !IsBusy;

    private bool CanGenerateKml() => _selectedFile is not null && _inspection is not null && FieldMappings.Count > 0 && MissingRequiredFieldCount == 0 && !IsBusy;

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
