// Title: Log load, translate, and save timings for Excel workbook localization using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells how to measure workbook load time during localization batch | track translation duration per worksheet with Aspose.Cells and Stopwatch | log save performance for localized .xlsx files in a C# batch process | identify bottlenecks in Excel localization using Aspose.Cells performance metrics | batch translate Excel workbooks and record step timings with Aspose.Cells C#
// Tags: Aspose.Cells workbook load timing | Aspose.Cells cell translation performance | Aspose.Cells save duration logging | C# Excel localization performance metrics | batch Excel translation stopwatch

using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

namespace LocalizationPerformanceLogger
{
    // Simple logger that writes to console and optionally to a daily log file.
    // The sample creates a thread‑safe logger, scans an input folder for .xlsx files, and for each workbook measures the time to load, translate string cells via a simple ITextTranslator, and save the localized file. Stopwatch instances capture load, translate, and save durations, which are written to the console and a daily log file, allowing developers to pinpoint performance bottlenecks in Excel localization batches.
    internal static class SimpleLogger
    {
        private static readonly object _lock = new object();
        private static string _logDirectory;
        private static string _currentLogFile;

        public static void Initialize(string logDirectory)
        {
            _logDirectory = logDirectory;
            Directory.CreateDirectory(_logDirectory);
            UpdateLogFile();
        }

        private static void UpdateLogFile()
        {
            var fileName = $"Log_{DateTime.Now:yyyyMMdd}.txt";
            _currentLogFile = Path.Combine(_logDirectory, fileName);
        }

        private static void Write(string level, string message)
        {
            var line = $"[{DateTime.Now:yyyy-MM-dd HH:mm:ss}] [{level}] {message}";
            Console.WriteLine(line);
            lock (_lock)
            {
                try
                {
                    File.AppendAllText(_currentLogFile, line + Environment.NewLine);
                }
                catch
                {
                    // Swallow logging failures – they should not stop the main process.
                }
            }
        }

        public static void Info(string message) => Write("INFO", message);
        public static void Warn(string message) => Write("WARN", message);
        public static void Error(string message) => Write("ERROR", message);
    }

    // Minimal translation interface – matches the methods used in this sample.
    public interface ITextTranslator
    {
        string Translate(string sourceText, string sourceLocale = null);
    }

    // Simple implementation of ITextTranslator that pretends to translate text.
    // In a real scenario, replace this with an actual translation service.
    public class SimpleTranslator : ITextTranslator
    {
        private readonly string _targetLocale;

        public SimpleTranslator(string targetLocale)
        {
            _targetLocale = targetLocale ?? "en";
        }

        public string Translate(string sourceText, string sourceLocale = null)
        {
            // Simulate some processing delay (e.g., network call) to make timing realistic.
            System.Threading.Thread.Sleep(5);
            // For demonstration, just append the target locale.
            return $"{sourceText}_{_targetLocale}";
        }
    }

    class Program
    {
        // Configuration constants – adjust as needed.
        private const string InputFolder = "InputWorkbooks";
        private const string OutputFolder = "LocalizedWorkbooks";
        private const string LogFolder = "Logs";
        private const string TargetLocale = "fr"; // Example: French

        static void Main(string[] args)
        {
            // Ensure required directories exist.
            Directory.CreateDirectory(OutputFolder);
            Directory.CreateDirectory(LogFolder);
            SimpleLogger.Initialize(LogFolder);

            SimpleLogger.Info("=== Localization Batch Processing Started ===");

            // Gather all Excel files from the input folder.
            string[] files;
            try
            {
                if (!Directory.Exists(InputFolder))
                {
                    SimpleLogger.Warn($"Input folder '{InputFolder}' does not exist. Exiting.");
                    return;
                }

                files = Directory.GetFiles(InputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
                if (files.Length == 0)
                {
                    SimpleLogger.Warn($"No .xlsx files found in '{InputFolder}'. Exiting.");
                    return;
                }
            }
            catch (Exception ex)
            {
                SimpleLogger.Error($"Failed to enumerate input files: {ex.Message}");
                return;
            }

            // Initialize the translator.
            ITextTranslator translator = new SimpleTranslator(TargetLocale);

            // Process each workbook.
            foreach (var filePath in files)
            {
                var fileName = Path.GetFileName(filePath);
                SimpleLogger.Info($"Processing file: {fileName}");

                var metrics = new Dictionary<string, long>();

                // 1. Load Workbook
                var swLoad = Stopwatch.StartNew();
                Workbook workbook = null;
                try
                {
                    if (!File.Exists(filePath))
                    {
                        SimpleLogger.Error($"File not found: {filePath}");
                        continue;
                    }

                    workbook = new Workbook(filePath);
                }
                catch (Exception ex)
                {
                    SimpleLogger.Error($"Failed to load workbook '{fileName}': {ex.Message}");
                    continue;
                }
                swLoad.Stop();
                metrics["LoadMs"] = swLoad.ElapsedMilliseconds;
                SimpleLogger.Info($"Load time: {metrics["LoadMs"]} ms");

                // 2. Localization (translate cell values)
                var swTranslate = Stopwatch.StartNew();
                try
                {
                    LocalizeWorkbook(workbook, translator);
                }
                catch (Exception ex)
                {
                    SimpleLogger.Error($"Localization error in '{fileName}': {ex.Message}");
                    continue;
                }
                swTranslate.Stop();
                metrics["TranslateMs"] = swTranslate.ElapsedMilliseconds;
                SimpleLogger.Info($"Translation time: {metrics["TranslateMs"]} ms");

                // 3. Save localized workbook
                var swSave = Stopwatch.StartNew();
                var outputPath = Path.Combine(OutputFolder,
                    Path.GetFileNameWithoutExtension(fileName) + $"_{TargetLocale}.xlsx");
                try
                {
                    workbook.Save(outputPath);
                }
                catch (Exception ex)
                {
                    SimpleLogger.Error($"Failed to save localized workbook '{outputPath}': {ex.Message}");
                    continue;
                }
                swSave.Stop();
                metrics["SaveMs"] = swSave.ElapsedMilliseconds;
                SimpleLogger.Info($"Save time: {metrics["SaveMs"]} ms");

                // 4. Log summary for this file
                SimpleLogger.Info($"--- Summary for {fileName} ---");
                SimpleLogger.Info(
                    $"Load: {metrics["LoadMs"]} ms | Translate: {metrics["TranslateMs"]} ms | Save: {metrics["SaveMs"]} ms");
                SimpleLogger.Info($"--- End of {fileName} ---");
            }

            SimpleLogger.Info("=== Localization Batch Processing Completed ===");
        }

        /// <param name="workbook">The workbook to localize.</param>
        /// <param name="translator">Implementation of ITextTranslator.</param>
        private static void LocalizeWorkbook(Workbook workbook, ITextTranslator translator)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                // Determine the used range to limit iteration.
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        var cell = cells[row, col];
                        if (cell.Type == CellValueType.IsString && !string.IsNullOrEmpty(cell.StringValue))
                        {
                            string original = cell.StringValue;
                            string translated = translator.Translate(original);
                            cell.PutValue(translated);
                        }
                    }
                }
            }
        }
    }
}
