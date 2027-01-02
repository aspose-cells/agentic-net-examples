using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;

namespace WorksheetPerformanceMonitor
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the input Excel workbook (required)
        ///   2. Path to the log file (optional, defaults to "performance.log" in the executable directory)
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: WorksheetPerformanceMonitor <inputWorkbookPath> [logFilePath]");
                return;
            }

            string workbookPath = args[0];
            string logFilePath = args.Length >= 2 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "performance.log");

            // Ensure the workbook file exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at \"{workbookPath}\"");
                return;
            }

            // Prepare the logger
            using (var logger = new PerformanceLogger(logFilePath))
            {
                try
                {
                    logger.LogInfo($"=== Enumeration started for workbook \"{workbookPath}\" ===");
                    logger.LogInfo($"Start Time (UTC): {DateTime.UtcNow:O}");

                    // Load the workbook
                    var loadStopwatch = Stopwatch.StartNew();
                    Workbook workbook = new Workbook(workbookPath);
                    loadStopwatch.Stop();
                    logger.LogInfo($"Workbook loaded in {loadStopwatch.Elapsed.TotalSeconds:F3} seconds.");

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        EnumerateWorksheet(sheet, logger);
                    }

                    logger.LogInfo($"End Time (UTC): {DateTime.UtcNow:O}");
                    logger.LogInfo("=== Enumeration completed ===");
                }
                catch (Exception ex)
                {
                    logger.LogError("An unexpected exception occurred.", ex);
                    Console.WriteLine($"Fatal error: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// Enumerates all used cells of a worksheet while measuring the time taken.
        /// </summary>
        private static void EnumerateWorksheet(Worksheet worksheet, PerformanceLogger logger)
        {
            string sheetName = worksheet.Name ?? "UnnamedSheet";
            logger.LogInfo($"--- Processing worksheet \"{sheetName}\" ---");

            // Determine the used range
            int maxRow = worksheet.Cells.MaxDataRow;
            int maxCol = worksheet.Cells.MaxDataColumn;

            logger.LogInfo($"Used range: Rows 0-{maxRow}, Columns 0-{maxCol}");

            var enumerationStopwatch = Stopwatch.StartNew();

            // Simple enumeration: read each cell's value (no modification)
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    // Access the cell; this forces Aspose.Cells to materialize the cell object
                    Cell cell = worksheet.Cells[row, col];
                    // Read the value (could be null)
                    var value = cell.Value;
                    // No further processing – the purpose is to measure enumeration overhead
                }
            }

            enumerationStopwatch.Stop();
            logger.LogInfo($"Worksheet \"{sheetName}\" enumeration completed in {enumerationStopwatch.Elapsed.TotalSeconds:F3} seconds.");
        }
    }

    /// <summary>
    /// Simple logger that writes timestamped entries to a text file.
    /// It also writes errors with stack traces.
    /// </summary>
    internal sealed class PerformanceLogger : IDisposable
    {
        private readonly StreamWriter _writer;
        private bool _disposed;

        public PerformanceLogger(string logFilePath)
        {
            // Ensure the directory exists
            string directory = Path.GetDirectoryName(logFilePath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Open the file in append mode, UTF-8 encoding
            _writer = new StreamWriter(new FileStream(logFilePath, FileMode.Append, FileAccess.Write, FileShare.Read))
            {
                AutoFlush = true
            };
        }

        public void LogInfo(string message)
        {
            WriteEntry("INFO", message);
        }

        public void LogError(string message, Exception ex)
        {
            WriteEntry("ERROR", $"{message} Exception: {ex.GetType().FullName} - {ex.Message}");
            WriteEntry("ERROR", $"StackTrace: {ex.StackTrace}");
        }

        private void WriteEntry(string level, string message)
        {
            string timestamp = DateTime.UtcNow.ToString("o"); // ISO 8601 format
            _writer.WriteLine($"{timestamp} [{level}] {message}");
        }

        public void Dispose()
        {
            if (!_disposed)
            {
                _writer?.Dispose();
                _disposed = true;
            }
        }
    }
}