// Title: How to skip corrupted Excel workbooks during batch processing with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells batch process skip corrupted .xlsx files | handle CellsException when loading workbooks from a folder using Aspose.Cells | continue processing other Excel files after a load error with Aspose.Cells C# | log and ignore corrupted Excel workbook while iterating files in C# | save processed copy of workbook with custom suffix after successful load using Aspose.Cells
// Tags: Aspose.Cells workbook loading error handling | batch processing multiple Excel files Aspose.Cells | handling CellsException for corrupted workbooks | logging and continuing after Excel load failure C# | saving processed workbook with custom suffix Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace BatchWorkbookProcessor
{
    // Simple logger that writes to console and optionally to a log file
    // The example scans a folder for .xlsx, .xls, and .xlsm files, logs progress, and attempts to load each workbook with Aspose.Cells. It catches CellsException for corrupted or unsupported files and generic exceptions for other load errors, logs the issue, and moves to the next file. Successfully loaded workbooks have their worksheet count written to cell A1, are saved with a "_processed" suffix, and resources are disposed, allowing the batch to continue despite individual file failures.
    public static class Logger
    {
        private static readonly string LogFilePath = "processing.log";

        public static void Info(string message)
        {
            WriteLine($"INFO: {message}");
        }

        public static void Warn(string message)
        {
            WriteLine($"WARN: {message}");
        }

        public static void Error(string message)
        {
            WriteLine($"ERROR: {message}");
        }

        private static void WriteLine(string line)
        {
            Console.WriteLine(line);
            try
            {
                File.AppendAllText(LogFilePath, $"{DateTime.Now:u} {line}{Environment.NewLine}");
            }
            catch
            {
                // Swallow any logging errors – we never want logging to stop processing
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Determine the folder to scan
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Logger.Error($"The folder \"{folderPath}\" does not exist.");
                return;
            }

            Logger.Info($"Starting batch processing in folder: {folderPath}");

            // Gather all Excel files (both .xlsx and .xls) – you can extend the filter as needed
            string[] workbookFiles = Directory.GetFiles(folderPath, "*.*", SearchOption.TopDirectoryOnly);
            var excelFiles = new List<string>();
            foreach (var file in workbookFiles)
            {
                string ext = Path.GetExtension(file).ToLowerInvariant();
                if (ext == ".xlsx" || ext == ".xls" || ext == ".xlsm")
                {
                    excelFiles.Add(file);
                }
            }

            if (excelFiles.Count == 0)
            {
                Logger.Warn("No Excel files found to process.");
                return;
            }

            // Process each workbook individually
            foreach (var filePath in excelFiles)
            {
                ProcessWorkbook(filePath);
            }

            Logger.Info("Batch processing completed.");
        }

        /// <summary>
        /// Attempts to load a workbook, performs a trivial operation (e.g., counting worksheets),
        /// and saves a copy with a suffix. Any exception caused by a corrupted file is caught,
        /// logged, and the method returns without aborting the whole batch.
        /// </summary>
        /// <param name="filePath">Full path to the workbook file.</param>
        private static void ProcessWorkbook(string filePath)
        {
            Logger.Info($"Processing file: {Path.GetFileName(filePath)}");

            Workbook workbook = null;
            try
            {
                // Attempt to load the workbook. Aspose.Cells throws CellsException for corrupted files.
                workbook = new Workbook(filePath);
            }
            catch (CellsException ex)
            {
                // Specific Aspose.Cells exception – most likely a corrupted or unsupported file.
                Logger.Error($"Failed to load workbook \"{Path.GetFileName(filePath)}\". CellsException: {ex.Message}");
                // Continue with the next file.
                return;
            }
            catch (Exception ex)
            {
                // Any other unexpected exception.
                Logger.Error($"Unexpected error loading \"{Path.GetFileName(filePath)}\": {ex.GetType().Name} - {ex.Message}");
                return;
            }

            try
            {
                // Example operation: count worksheets and write the count into the first cell of the first sheet.
                int sheetCount = workbook.Worksheets.Count;
                Logger.Info($"Workbook contains {sheetCount} worksheet(s).");

                Worksheet firstSheet = workbook.Worksheets[0];
                firstSheet.Cells["A1"].PutValue($"Sheets: {sheetCount}");

                // Save a copy with a "_processed" suffix to demonstrate successful handling.
                string directory = Path.GetDirectoryName(filePath);
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
                string extension = Path.GetExtension(filePath);
                string outputPath = Path.Combine(directory, $"{fileNameWithoutExt}_processed{extension}");

                workbook.Save(outputPath);
                Logger.Info($"Successfully saved processed workbook to \"{Path.GetFileName(outputPath)}\".");
            }
            catch (Exception ex)
            {
                // Any exception that occurs after the workbook has been successfully loaded.
                Logger.Error($"Error processing \"{Path.GetFileName(filePath)}\": {ex.GetType().Name} - {ex.Message}");
                // The workbook is already loaded, but we cannot continue processing this file.
            }
            finally
            {
                // Explicitly release resources (optional, but good practice for large batches).
                workbook?.Dispose();
            }
        }
    }
}
