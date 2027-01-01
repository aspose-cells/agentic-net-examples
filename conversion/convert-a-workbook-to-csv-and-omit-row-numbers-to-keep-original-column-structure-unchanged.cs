using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToCsv
{
    class Program
    {
        /// <summary>
        /// Converts an Excel workbook to a CSV file while preserving the original column layout.
        /// Row numbers are not added to the output; only cell values are written.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source workbook (e.g., input.xlsx)
        /// args[1] - Path to the destination CSV file (e.g., output.csv)
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookToCsv <inputWorkbookPath> <outputCsvPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (auto-detect format)
                Workbook workbook = new Workbook(inputPath);

                // Configure CSV (text) save options
                TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    // Use comma as the delimiter; change if a different separator is required
                    Separator = ',',
                    // Ensure UTF-8 encoding for broad character support
                    Encoding = System.Text.Encoding.UTF8,
                    // Do not export row numbers – Aspose.Cells does not add them by default,
                    // but we explicitly keep the default behavior.
                    ExportAllSheets = false, // Export only the active sheet
                    // Optional: keep separators for completely blank rows if you need empty lines
                    KeepSeparatorsForBlankRow = false
                };

                // Save the active worksheet as CSV
                workbook.Save(outputPath, csvOptions);

                Console.WriteLine($"Workbook \"{Path.GetFileName(inputPath)}\" successfully converted to CSV:");
                Console.WriteLine(outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}