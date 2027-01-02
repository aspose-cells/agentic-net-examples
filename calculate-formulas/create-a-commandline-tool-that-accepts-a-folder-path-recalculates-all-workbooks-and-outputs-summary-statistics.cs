using System;
using System.IO;
using System.Diagnostics;
using Aspose.Cells;

namespace WorkbookRecalculator
{
    class Program
    {
        // Counters for summary statistics
        private class Stats
        {
            public int TotalFilesFound { get; set; } = 0;
            public int ProcessedSuccessfully { get; set; } = 0;
            public int ProcessedFailed { get; set; } = 0;
            public int TotalWorksheets { get; set; } = 0;
            public TimeSpan TotalProcessingTime { get; set; } = TimeSpan.Zero;
        }

        static void Main(string[] args)
        {
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: WorkbookRecalculator <folderPath>");
                return;
            }

            string folderPath = args[0];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported Excel file extensions (case‑insensitive)
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods", ".csv" };

            var stats = new Stats();
            var stopwatch = Stopwatch.StartNew();

            foreach (string filePath in Directory.EnumerateFiles(folderPath, "*.*", SearchOption.AllDirectories))
            {
                if (Array.Exists(extensions, ext => ext.Equals(Path.GetExtension(filePath), StringComparison.OrdinalIgnoreCase)))
                {
                    stats.TotalFilesFound++;
                    ProcessWorkbook(filePath, stats);
                }
            }

            stopwatch.Stop();
            stats.TotalProcessingTime = stopwatch.Elapsed;

            // Output summary
            Console.WriteLine();
            Console.WriteLine("=== Recalculation Summary ===");
            Console.WriteLine($"Folder processed          : {folderPath}");
            Console.WriteLine($"Total workbook files found: {stats.TotalFilesFound}");
            Console.WriteLine($"Successfully processed    : {stats.ProcessedSuccessfully}");
            Console.WriteLine($"Failed to process         : {stats.ProcessedFailed}");
            Console.WriteLine($"Total worksheets processed: {stats.TotalWorksheets}");
            Console.WriteLine($"Total elapsed time        : {stats.TotalProcessingTime}");
        }

        private static void ProcessWorkbook(string filePath, Stats stats)
        {
            Console.WriteLine($"Processing: {filePath}");
            var sw = Stopwatch.StartNew();

            try
            {
                // Load the workbook (auto‑detect format)
                using (Workbook workbook = new Workbook(filePath))
                {
                    // Recalculate all formulas in the workbook
                    workbook.CalculateFormula();

                    // Save the workbook back to the same file (overwrites original)
                    // Preserve original format by using the same SaveFormat as the loaded file
                    SaveFormat format = GetSaveFormatFromExtension(Path.GetExtension(filePath));
                    workbook.Save(filePath, format);

                    // Update statistics
                    stats.ProcessedSuccessfully++;
                    stats.TotalWorksheets += workbook.Worksheets.Count;
                }

                sw.Stop();
                Console.WriteLine($"  Success (elapsed {sw.Elapsed})");
            }
            catch (Exception ex)
            {
                sw.Stop();
                stats.ProcessedFailed++;
                Console.WriteLine($"  Failed: {ex.Message}");
                // Optionally log stack trace or write to a log file
            }
        }

        // Map file extension to Aspose.Cells SaveFormat enum
        private static SaveFormat GetSaveFormatFromExtension(string extension)
        {
            switch (extension.ToLowerInvariant())
            {
                case ".xls":
                    return SaveFormat.Excel97To2003;
                case ".xlsx":
                    return SaveFormat.Xlsx;
                case ".xlsm":
                    return SaveFormat.Xlsm;
                case ".xlsb":
                    return SaveFormat.Xlsb;
                case ".ods":
                    return SaveFormat.ODS;
                case ".csv":
                    return SaveFormat.CSV;
                default:
                    // Default to Xlsx if unknown; the Save call will still succeed for most cases
                    return SaveFormat.Xlsx;
            }
        }
    }
}