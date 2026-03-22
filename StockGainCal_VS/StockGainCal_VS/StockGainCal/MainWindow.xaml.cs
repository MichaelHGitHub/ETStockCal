using System.IO;
using System.Windows;
using Microsoft.Win32;
using StockGainCal.Services;

namespace StockGainCal;

public partial class MainWindow : Window
{
    private readonly ExcelImportService _import = new();
    private readonly FxRateLoader _fx = new();
    private readonly ExcelExportService _export = new();

    private string? _inputPath;

    public MainWindow()
    {
        InitializeComponent();
    }

    private void BrowseButton_OnClick(object sender, RoutedEventArgs e)
    {
        var dlg = new OpenFileDialog
        {
            Filter = "Excel files|*.xlsx;*.xlsm|All files|*.*",
            CheckFileExists = true,
        };
        if (dlg.ShowDialog(this) != true)
            return;

        _inputPath = dlg.FileName;
        InputPathBox.Text = _inputPath;
        GenerateButton.IsEnabled = true;
        StatusBlock.Text = "Ready. Click Generate to fetch rates and write trades_with_CAD.xlsx.";
    }

    private async void GenerateButton_OnClick(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrEmpty(_inputPath))
        {
            MessageBox.Show(this, "Choose an input file first.", "StockGainCal", MessageBoxButton.OK, MessageBoxImage.Information);
            return;
        }

        GenerateButton.IsEnabled = false;
        BrowseButton.IsEnabled = false;
        BusyBar.Visibility = Visibility.Visible;
        StatusBlock.Text = "Reading workbook…";

        try
        {
            var import = _import.Import(_inputPath);
            if (!import.Success || import.Rows is null)
            {
                StatusBlock.Text = import.ErrorMessage ?? "Import failed.";
                MessageBox.Show(this, import.ErrorMessage ?? "Import failed.", "Import error", MessageBoxButton.OK, MessageBoxImage.Warning);
                return;
            }

            var rows = import.Rows;
            var dates = rows.SelectMany(r => new[] { r.DateAcquired, r.DateSold }).ToHashSet();

            StatusBlock.Text = "Fetching USD/CAD from Bank of Canada…";
            var fx = await _fx.LoadCoveringAsync(dates, CancellationToken.None);

            var dir = Path.GetDirectoryName(_inputPath);
            if (string.IsNullOrEmpty(dir))
            {
                MessageBox.Show(this, "Could not determine the input folder.", "StockGainCal", MessageBoxButton.OK, MessageBoxImage.Error);
                return;
            }

            var outputPath = Path.Combine(dir, "trades_with_CAD.xlsx");
            var existed = File.Exists(outputPath);

            StatusBlock.Text = "Writing trades_with_CAD.xlsx…";
            _export.Write(outputPath, rows, fx);

            var msg = existed
                ? $"Saved (overwritten):{Environment.NewLine}{outputPath}"
                : $"Saved:{Environment.NewLine}{outputPath}";

            StatusBlock.Text = msg;
            MessageBox.Show(this, msg, "Done", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            StatusBlock.Text = ex.Message;
            MessageBox.Show(this, ex.Message, "Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            BusyBar.Visibility = Visibility.Collapsed;
            GenerateButton.IsEnabled = true;
            BrowseButton.IsEnabled = true;
        }
    }
}
