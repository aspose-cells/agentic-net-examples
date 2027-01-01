// Title: Export each worksheet of an Excel workbook to separate UTF-8 CSV files with a custom delimiter using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export individual sheets to CSV with custom separator | How to save Excel worksheets as UTF-8 CSV files using Aspose.Cells .NET | Generate separate CSV files per worksheet with a specific delimiter in Aspose.Cells | Aspose.Cells TxtSaveOptions custom delimiter and UTF-8 encoding for multiple sheets | Command line tool to convert each Excel sheet to CSV using Aspose.Cells
// Tags: Aspose.Cells worksheet to CSV conversion | custom CSV delimiter TxtSaveOptions | UTF-8 encoding for CSV export Aspose.Cells | export multiple sheets as separate CSV files | sanitize worksheet name for file output

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace CsvExportExample
{
    // The C# program loads an Excel workbook with Aspose.Cells, iterates through all worksheets, and saves each one as an individual CSV file. TxtSaveOptions are configured with a user‑specified single‑character delimiter (default ';'), UTF‑8 encoding, and ExportAllSheets set to false. File names are sanitized to ensure they are valid for the operating system.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the source Excel file (required)
        /// args[1] – custom delimiter character (optional, default is ';')
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: CsvExportExample <excelFilePath> [delimiter]");
                Console.WriteLine("Example: CsvExportExample \"C:\\Data\\Report.xlsx\" \",\"");
                return;
            }

            string excelPath = args[0];
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                return;
            }

            // Determine the delimiter (default ';')
            char delimiter = ';';
            if (args.Length >= 2 && !string.IsNullOrEmpty(args[1]))
            {
                if (args[1].Length != 1)
                {
                    Console.WriteLine("Error: Delimiter must be a single character.");
                    return;
                }
                delimiter = args[1][0];
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Prepare save options common to all worksheets
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    Separator = delimiter,
                    Encoding = Encoding.UTF8,
                    ExportAllSheets = false   // Export only the active sheet
                };

                // Iterate through each worksheet
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    // Activate the current worksheet
                    workbook.Worksheets.ActiveSheetIndex = i;
                    Worksheet sheet = workbook.Worksheets[i];

                    // Build output CSV file name (e.g., Sheet1.csv)
                    string safeSheetName = GetSafeFileName(sheet.Name);
                    string outputFileName = $"{Path.GetFileNameWithoutExtension(excelPath)}_{safeSheetName}.csv";

                    // Save the active sheet as CSV using the configured options
                    workbook.Save(outputFileName, saveOptions);

                    Console.WriteLine($"Worksheet \"{sheet.Name}\" exported to \"{outputFileName}\" using delimiter '{delimiter}'.");
                }

                Console.WriteLine("All worksheets have been successfully exported.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Generates a file‑system safe name by removing or replacing invalid characters.
        /// </summary>
        private static string GetSafeFileName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            // Trim spaces and limit length to avoid OS limits
            return name.Trim().Replace(' ', '_');
        }
    }
}
