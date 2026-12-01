// Title: Convert an Excel workbook to individual CSV files per worksheet while omitting the header row using Aspose.Cells for .NET
// Common Searches: c# aspocells export each worksheet to csv without the first row | how to skip header row when saving Excel sheet as CSV with Aspose.Cells | generate separate CSV files from a workbook using TxtSaveOptions ExportArea | aspocells save worksheets as csv files and remove column titles in C# | create output folder and export sheets to csv with safe file names using Aspose.Cells
// Tags: Aspose.Cells TxtSaveOptions ExportArea startRow 1 | convert worksheet to CSV without header | save each sheet as individual CSV file | make worksheet name file‑system safe | skip header row during CSV export

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToCsvNoHeaders
{
    // The program loads an Excel workbook, creates an output directory, and iterates through each worksheet. Using TxtSaveOptions with an ExportArea that starts at row 1, it skips the header row, sanitizes the worksheet name for a valid file name, and saves each sheet as a separate CSV file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookToCsvNoHeaders <inputWorkbookPath> [outputDirectory]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputDir;
            if (args.Length >= 2)
            {
                outputDir = args[1];
            }
            else
            {
                outputDir = Path.Combine(Path.GetDirectoryName(inputPath) ?? Directory.GetCurrentDirectory(), "CsvOutput");
            }

            try
            {
                // Ensure output directory exists
                Directory.CreateDirectory(outputDir);

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Process each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine the data range (skip the first row which is assumed to be the header)
                    int startRow = 1; // zero‑based index; row 0 is the header
                    int maxDataRow = sheet.Cells.MaxDataRow;
                    int startColumn = 0;
                    int maxDataColumn = sheet.Cells.MaxDataColumn;

                    // If there is no data beyond the header, skip this sheet
                    if (maxDataRow < startRow)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains no data rows beyond the header. Skipping.");
                        continue;
                    }

                    // Configure CSV (text) save options
                    TxtSaveOptions saveOptions = new TxtSaveOptions
                    {
                        Separator = ',',                     // Use comma as delimiter
                        SeparatorString = ",",               // Explicit string version (optional)
                        ExportAllSheets = false,             // Export only the active sheet
                        ExportQuotePrefix = false,           // Do not export leading quote prefix
                        ExportArea = new CellArea
                        {
                            StartRow = startRow,
                            EndRow = maxDataRow,
                            StartColumn = startColumn,
                            EndColumn = maxDataColumn
                        }
                    };

                    // Build output file name (sanitize for file system)
                    string safeSheetName = MakeFileSystemSafe(sheet.Name);
                    string outputPath = Path.Combine(outputDir, $"{safeSheetName}.csv");

                    // Activate the current sheet before saving
                    workbook.Worksheets.ActiveSheetIndex = sheet.Index;

                    // Save as CSV
                    workbook.Save(outputPath, saveOptions);
                    Console.WriteLine($"Saved worksheet \"{sheet.Name}\" to \"{outputPath}\" (header excluded).");
                }

                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during conversion: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
