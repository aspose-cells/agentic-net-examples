using System;
using System.IO;
using Aspose.Cells;

namespace ExportAllSheetsToCsv
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expected arguments:
        ///   1. Path to the source workbook (any format supported by Aspose.Cells).
        ///   2. Path for the output CSV file.
        /// Example:
        ///   ExportAllSheetsToCsv.exe "C:\Data\Sample.xlsx" "C:\Data\AllSheets.csv"
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: ExportAllSheetsToCsv <inputWorkbookPath> <outputCsvPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file does not exist: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Configure text save options for CSV output.
                TxtSaveOptions saveOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    // Export all worksheets into a single CSV file.
                    ExportAllSheets = true,
                    // Use comma as the separator (standard CSV).
                    Separator = ',',
                    // Ensure UTF-8 encoding for broad character support.
                    Encoding = System.Text.Encoding.UTF8
                };

                // Ensure the directory for the output file exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as a CSV file with the configured options.
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Successfully exported all worksheets to CSV: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}