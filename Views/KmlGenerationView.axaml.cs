using System;
using Avalonia.Controls;
using Avalonia.Interactivity;
using Avalonia.Platform.Storage;
using primeagen.ViewModels;

namespace primeagen.Views;

public partial class KmlGenerationView : UserControl
{
    public KmlGenerationView()
    {
        InitializeComponent();
    }

    private async void SelectWorkbook_OnClick(object? sender, RoutedEventArgs e)
    {
        var topLevel = TopLevel.GetTopLevel(this);
        if (topLevel == null) return;

        var files = await topLevel.StorageProvider.OpenFilePickerAsync(new FilePickerOpenOptions
        {
            Title = "Select Excel Workbook",
            AllowMultiple = false,
            FileTypeFilter = new[] 
            { 
                new FilePickerFileType("Excel Files") 
                { 
                    Patterns = new[] { "*.xlsx", "*.xls", "*.csv" },
                    AppleUniformTypeIdentifiers = new[] { "org.openxmlformats.spreadsheetml.sheet", "com.microsoft.excel.xls" },
                    MimeTypes = new[] { "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet", "application/vnd.ms-excel" }
                } 
            }
        });

        if (files.Count >= 1 && DataContext is KmlGenerationViewModel vm)
        {
            var file = files[0];
            var props = await file.GetBasicPropertiesAsync();
            
            var sizeBytes = props.Size ?? 0;
            string sizeStr;
            if (sizeBytes < 1024 * 1024) 
                sizeStr = $"{Math.Max(1, Math.Round(sizeBytes / 102.4) / 10)} KB";
            else 
                sizeStr = $"{Math.Round((sizeBytes / (1024.0 * 1024.0)) * 10) / 10} MB";

            await vm.FileSelectedAsync(file, sizeStr);
        }
    }

    private async void DownloadArchive_OnClick(object? sender, RoutedEventArgs e)
    {
        var topLevel = TopLevel.GetTopLevel(this);
        if (topLevel != null && DataContext is KmlGenerationViewModel vm)
        {
            await vm.SaveArchiveAsync(topLevel.StorageProvider);
        }
    }
}