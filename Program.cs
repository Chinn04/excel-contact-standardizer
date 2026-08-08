using System;
using System.Collections.Generic;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading.Tasks;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Media;
using ClosedXML.Excel;
using Microsoft.Win32;

namespace ContactStandardizerGui;

public class Program : Application
{
    [STAThread]
    public static void Main()
    {
        var app = new Program();
        app.Run(new MainWindow());
    }
}

public class MainWindow : Window
{
    private readonly TextBox _txtFilePath;
    private readonly Button _btnBrowse;
    private readonly Button _btnProcess;
    private readonly Button _btnDownload;
    private readonly TextBlock _txtLog;
    private readonly ScrollViewer _logScrollViewer;
    private readonly ProgressBar _progressBar;
    
    private string _selectedFilePath = string.Empty;
    private string _processedTempFilePath = string.Empty;

    public MainWindow()
    {
        Title = "Excel Contact Number Standardizer";
        Height = 520;
        Width = 650;
        WindowStartupLocation = WindowStartupLocation.CenterScreen;
        ResizeMode = ResizeMode.CanMinimize;
        Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#F4F4F9"));

        // Main Grid Layout
        var mainGrid = new Grid { Margin = new Thickness(20) };
        mainGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        mainGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        mainGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });
        mainGrid.RowDefinitions.Add(new RowDefinition { Height = new GridLength(1, GridUnitType.Star) });
        mainGrid.RowDefinitions.Add(new RowDefinition { Height = GridLength.Auto });

        // 1. Header
        var titleText = new TextBlock
        {
            Text = "Excel Contact Number Standardizer",
            FontSize = 20,
            FontWeight = FontWeights.Bold,
            Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#2C3E50")),
            Margin = new Thickness(0, 0, 0, 15)
        };
        Grid.SetRow(titleText, 0);
        mainGrid.Children.Add(titleText);

        // 2. Local File Explorer Browse Panel
        var fileGrid = new Grid { Margin = new Thickness(0, 0, 0, 15) };
        fileGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        fileGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = GridLength.Auto });

        _txtFilePath = new TextBox
        {
            Height = 35,
            VerticalContentAlignment = VerticalAlignment.Center,
            Padding = new Thickness(8, 0, 8, 0),
            FontSize = 13,
            IsReadOnly = true,
            Background = Brushes.White,
            BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#BDC3C7")),
            Text = "Browse and select an Excel file from File Explorer..."
        };
        Grid.SetColumn(_txtFilePath, 0);

        _btnBrowse = new Button
        {
            Content = "Browse...",
            Width = 100,
            Height = 35,
            Margin = new Thickness(10, 0, 0, 0),
            Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#3498DB")),
            Foreground = Brushes.White,
            FontWeight = FontWeights.SemiBold,
            BorderThickness = new Thickness(0)
        };
        _btnBrowse.Click += BtnBrowse_Click;
        Grid.SetColumn(_btnBrowse, 1);

        fileGrid.Children.Add(_txtFilePath);
        fileGrid.Children.Add(_btnBrowse);
        Grid.SetRow(fileGrid, 1);
        mainGrid.Children.Add(fileGrid);

        // 3. Action Buttons Panel (Process & Download)
        var actionGrid = new Grid { Margin = new Thickness(0, 0, 0, 15) };
        actionGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });
        actionGrid.ColumnDefinitions.Add(new ColumnDefinition { Width = new GridLength(1, GridUnitType.Star) });

        _btnProcess = new Button
        {
            Content = "Process & Standardize Contacts",
            Height = 40,
            Margin = new Thickness(0, 0, 5, 0),
            Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#2ECC71")),
            Foreground = Brushes.White,
            FontSize = 13,
            FontWeight = FontWeights.Bold,
            BorderThickness = new Thickness(0),
            IsEnabled = false
        };
        _btnProcess.Click += BtnProcess_Click;
        Grid.SetColumn(_btnProcess, 0);

        _btnDownload = new Button
        {
            Content = "Download Updated File",
            Height = 40,
            Margin = new Thickness(5, 0, 0, 0),
            Background = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#8E44AD")),
            Foreground = Brushes.White,
            FontSize = 13,
            FontWeight = FontWeights.Bold,
            BorderThickness = new Thickness(0),
            IsEnabled = false
        };
        _btnDownload.Click += BtnDownload_Click;
        Grid.SetColumn(_btnDownload, 1);

        actionGrid.Children.Add(_btnProcess);
        actionGrid.Children.Add(_btnDownload);
        Grid.SetRow(actionGrid, 2);
        mainGrid.Children.Add(actionGrid);

        // 4. Console Log Panel
        var logBorder = new Border
        {
            Background = Brushes.White,
            BorderBrush = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#BDC3C7")),
            BorderThickness = new Thickness(1),
            CornerRadius = new CornerRadius(3),
            Padding = new Thickness(10)
        };

        _txtLog = new TextBlock
        {
            FontFamily = new FontFamily("Consolas"),
            FontSize = 12,
            Foreground = new SolidColorBrush((Color)ColorConverter.ConvertFromString("#333333")),
            TextWrapping = TextWrapping.Wrap,
            Text = "Ready. Click 'Browse...' to select an Excel file from your computer."
        };

        _logScrollViewer = new ScrollViewer
        {
            VerticalScrollBarVisibility = ScrollBarVisibility.Auto,
            Content = _txtLog
        };

        logBorder.Child = _logScrollViewer;
        Grid.SetRow(logBorder, 3);
        mainGrid.Children.Add(logBorder);

        // 5. Progress Bar
        _progressBar = new ProgressBar
        {
            Height = 10,
            Margin = new Thickness(0, 15, 0, 0),
            Visibility = Visibility.Collapsed
        };
        Grid.SetRow(_progressBar, 4);
        mainGrid.Children.Add(_progressBar);

        Content = mainGrid;
    }

    private void BtnBrowse_Click(object sender, RoutedEventArgs e)
    {
        // Opens native Windows File Explorer
        var openFileDialog = new OpenFileDialog
        {
            Filter = "Excel Files (*.xlsx)|*.xlsx",
            Title = "Select Excel File From Computer"
        };

        if (openFileDialog.ShowDialog() == true)
        {
            _selectedFilePath = openFileDialog.FileName;
            _txtFilePath.Text = _selectedFilePath;
            _btnProcess.IsEnabled = true;
            _btnDownload.IsEnabled = false;
            _processedTempFilePath = string.Empty;
            LogMessage($"File loaded: {_selectedFilePath}");
        }
    }

    private async void BtnProcess_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrWhiteSpace(_selectedFilePath) || !File.Exists(_selectedFilePath))
        {
            MessageBox.Show("Please select a valid Excel file.", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        string tempDir = Path.GetTempPath();
        _processedTempFilePath = Path.Combine(tempDir, $"formatted_{Guid.NewGuid():N}.xlsx");

        SetUiState(isProcessing: true);
        LogMessage("Processing started...");

        try
        {
            await Task.Run(() => ProcessWorkbook(_selectedFilePath, _processedTempFilePath));
            
            _btnDownload.IsEnabled = true;
            LogMessage("\nSUCCESS: Formatting complete! Click 'Download Updated File' to save your file locally.");
            MessageBox.Show("Processing complete! Click 'Download Updated File' to save your updated file.", 
                            "Success", MessageBoxButton.OK, MessageBoxImage.Information);
        }
        catch (Exception ex)
        {
            _btnDownload.IsEnabled = false;
            LogMessage($"\nERROR: {ex.Message}");
            MessageBox.Show($"An error occurred while processing:\n{ex.Message}", "Processing Error", MessageBoxButton.OK, MessageBoxImage.Error);
        }
        finally
        {
            SetUiState(isProcessing: false);
        }
    }

    private void BtnDownload_Click(object sender, RoutedEventArgs e)
    {
        if (string.IsNullOrEmpty(_processedTempFilePath) || !File.Exists(_processedTempFilePath))
        {
            MessageBox.Show("No processed file is available to save.", "Error", MessageBoxButton.OK, MessageBoxImage.Error);
            return;
        }

        string defaultFileName = $"{Path.GetFileNameWithoutExtension(_selectedFilePath)}_formatted.xlsx";

        // Opens native Windows File Explorer Save Dialog
        var saveFileDialog = new SaveFileDialog
        {
            Filter = "Excel Files (*.xlsx)|*.xlsx",
            Title = "Save Standardized Excel File",
            FileName = defaultFileName
        };

        if (saveFileDialog.ShowDialog() == true)
        {
            try
            {
                File.Copy(_processedTempFilePath, saveFileDialog.FileName, overwrite: true);
                LogMessage($"File saved successfully at: {saveFileDialog.FileName}");
                MessageBox.Show($"File saved successfully!\n\nLocation:\n{saveFileDialog.FileName}", "Saved Successfully", MessageBoxButton.OK, MessageBoxImage.Information);
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Failed to save file:\n{ex.Message}", "Save Error", MessageBoxButton.OK, MessageBoxImage.Error);
            }
        }
    }

    private void ProcessWorkbook(string inputPath, string outputPath)
    {
        // 1. Repair/Strip corrupted internal hyperlinked XML files without relying on external OpenXML handlers
        CleanMalformedHyperlinks(inputPath, outputPath);

        // 2. Open repaired file with ClosedXML and process contact numbers
        using var workbook = new XLWorkbook(outputPath);

        foreach (IXLWorksheet worksheet in workbook.Worksheets)
        {
            if (worksheet.FirstRowUsed() == null) continue;

            IXLRow headerRow = worksheet.Row(1);
            List<int> targetColumnIndexes = IdentifyContactColumns(headerRow);

            if (targetColumnIndexes.Count == 0)
            {
                Dispatcher.Invoke(() => LogMessage($"Sheet '{worksheet.Name}': No contact/mobile columns detected. Kept unchanged."));
                continue;
            }

            Dispatcher.Invoke(() => LogMessage($"Sheet '{worksheet.Name}': Identified contact column(s) at index(es): {string.Join(", ", targetColumnIndexes)}"));

            int lastRow = worksheet.LastRowUsed()?.RowNumber() ?? 1;

            for (int rowNum = 2; rowNum <= lastRow; rowNum++)
            {
                IXLRow row = worksheet.Row(rowNum);

                foreach (int colIndex in targetColumnIndexes)
                {
                    IXLCell cell = row.Cell(colIndex);

                    string rawValue = cell.GetString().Trim();

                    if (string.IsNullOrEmpty(rawValue) && !cell.IsEmpty())
                    {
                        rawValue = cell.Value.ToString()?.Trim() ?? string.Empty;
                    }

                    if (string.IsNullOrWhiteSpace(rawValue)) continue;

                    string digitsOnly = ExtractDigits(rawValue);

                    if (string.IsNullOrEmpty(digitsOnly)) continue;

                    string formattedContact = FormatPhoneNumber(digitsOnly);

                    cell.Value = formattedContact;
                }
            }
        }

        workbook.Save();
    }

    private static void CleanMalformedHyperlinks(string inputPath, string outputPath)
    {
        File.Copy(inputPath, outputPath, overwrite: true);

        // Sanitize broken relationship target entries directly in zip archive
        using var archive = ZipFile.Open(outputPath, ZipArchiveMode.Update);
        var entries = new List<ZipArchiveEntry>(archive.Entries);

        foreach (var entry in entries)
        {
            if (entry.FullName.EndsWith(".rels", StringComparison.OrdinalIgnoreCase))
            {
                string content;
                using (var reader = new StreamReader(entry.Open()))
                {
                    content = reader.ReadToEnd();
                }

                if (content.Contains("TargetMode=\"External\""))
                {
                    // Clean invalid URI syntax from XML rels entries
                    string cleanedContent = Regex.Replace(content, @"Target=""[^""]*""", "Target=\"#\"");

                    entry.Delete();
                    var newEntry = archive.CreateEntry(entry.FullName);
                    using var writer = new StreamWriter(newEntry.Open());
                    writer.Write(cleanedContent);
                }
            }
        }
    }

    private static List<int> IdentifyContactColumns(IXLRow headerRow)
    {
        var matchedColumns = new List<int>();
        int lastColumn = headerRow.LastCellUsed()?.Address.ColumnNumber ?? 0;

        for (int colIndex = 1; colIndex <= lastColumn; colIndex++)
        {
            string rawHeader = headerRow.Cell(colIndex).GetString().Trim();
            if (string.IsNullOrWhiteSpace(rawHeader)) continue;

            if (IsContactHeader(rawHeader))
            {
                matchedColumns.Add(colIndex);
            }
        }

        return matchedColumns;
    }

    private static bool IsContactHeader(string header)
    {
        string normalized = NormalizeHeader(header);

        if (normalized.Contains("id") || normalized.Contains("account") || normalized.Contains("pin"))
        {
            return false;
        }

        bool isContact = Regex.IsMatch(normalized, @"^contact(no|num|number)?\d*$", RegexOptions.IgnoreCase);
        bool isMobile = Regex.IsMatch(normalized, @"^mobile(no|num|number)?\d*$", RegexOptions.IgnoreCase);
        bool isGeneralPhone = normalized.Equals("phone", StringComparison.OrdinalIgnoreCase) ||
                              normalized.Equals("phoneno", StringComparison.OrdinalIgnoreCase) ||
                              normalized.Equals("cell", StringComparison.OrdinalIgnoreCase);

        return isContact || isMobile || isGeneralPhone;
    }

    private static string NormalizeHeader(string header)
    {
        if (string.IsNullOrWhiteSpace(header)) return string.Empty;

        string text = header.ToLowerInvariant();
        text = text.Replace("number", "num")
                   .Replace("no.", "no")
                   .Replace("no_", "no");

        return Regex.Replace(text, @"[^a-z0-9]", "");
    }

    private static string ExtractDigits(string input)
    {
        if (string.IsNullOrEmpty(input)) return string.Empty;
        var sb = new StringBuilder(input.Length);

        foreach (char c in input)
        {
            if (char.IsDigit(c))
            {
                sb.Append(c);
            }
        }

        return sb.ToString();
    }

    private static string FormatPhoneNumber(string digits)
    {
        if (string.IsNullOrEmpty(digits)) return string.Empty;

        int len = digits.Length;

        if (len <= 3)
        {
            return $"({digits})";
        }
        else if (len <= 6)
        {
            string part1 = digits.Substring(0, 3);
            string part2 = digits.Substring(3);
            return $"({part1}) {part2}";
        }
        else
        {
            string part1 = digits.Substring(0, 3);
            string part2 = digits.Substring(3, 3);
            string part3 = digits.Substring(6);
            return $"({part1}) {part2}-{part3}";
        }
    }

    private void LogMessage(string message)
    {
        _txtLog.Text += $"\n[{DateTime.Now:HH:mm:ss}] {message}";
        _logScrollViewer.ScrollToBottom();
    }

    private void SetUiState(bool isProcessing)
    {
        _btnBrowse.IsEnabled = !isProcessing;
        _btnProcess.IsEnabled = !isProcessing;
        _progressBar.Visibility = isProcessing ? Visibility.Visible : Visibility.Collapsed;
        _progressBar.IsIndeterminate = isProcessing;
    }
}