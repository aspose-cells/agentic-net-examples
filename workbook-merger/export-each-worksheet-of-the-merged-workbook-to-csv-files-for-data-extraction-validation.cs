using System;
using System.IO;
using Aspose.Cells;

namespace ExportWorksheetsToCsv
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expected arguments:
        ///   1. Path to the merged workbook file (required).
        ///   2. Output directory for CSV files (optional, defaults to the current directory).
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: ExportWorksheetsToCsv <mergedWorkbookPath> [outputDirectory]");
                    return;
                }

                string workbookPath = args[0];
                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                    return;
                }

                string outputDir = args.Length > 1 ? args[1] : Directory.GetCurrentDirectory();
                if (!Directory.Exists(outputDir))
                {
                    Console.WriteLine($"Output directory '{outputDir}' does not exist. Attempting to create it.");
                    Directory.CreateDirectory(outputDir);
                }

                // Load the merged workbook
                Console.WriteLine($"Loading workbook from '{workbookPath}'...");
                Workbook workbook = new Workbook(workbookPath);

                // Prepare CSV save options (comma‑separated)
                TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv);
                csvOptions.Separator = ','; // Ensure standard CSV delimiter
                csvOptions.Encoding = System.Text.Encoding.UTF8;

                // Export each worksheet individually
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet sheet = workbook.Worksheets[i];
                    // Set the active sheet so that Save writes only this sheet
                    workbook.Worksheets.ActiveSheetIndex = i;

                    // Build a safe file name (remove invalid path characters)
                    string safeSheetName = GetSafeFileName(sheet.Name);
                    string csvFilePath = Path.Combine(outputDir, $"{safeSheetName}.csv");

                    Console.WriteLine($"Exporting worksheet '{sheet.Name}' to '{csvFilePath}'...");
                    workbook.Save(csvFilePath, csvOptions);
                }

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Returns a file‑system safe version of a worksheet name by removing or replacing invalid characters.
        /// </summary>
        private static string GetSafeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            // Trim whitespace and limit length to avoid OS limits
            name = name.Trim();
            if (name.Length > 100)
                name = name.Substring(0, 100);
            return string.IsNullOrEmpty(name) ? "Sheet" : name;
        }
    }
}