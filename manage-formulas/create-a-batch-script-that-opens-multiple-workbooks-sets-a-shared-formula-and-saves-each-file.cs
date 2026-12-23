using System;
using System.IO;
using Aspose.Cells;

namespace BatchSharedFormula
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Usage:
        ///   BatchSharedFormula.exe [folderPath] [optional:outputFolder]
        /// If no arguments are supplied, the program will look for Excel files in the current directory.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine source folder
            string sourceFolder;
            string outputFolder;

            if (args.Length >= 1 && Directory.Exists(args[0]))
            {
                sourceFolder = args[0];
            }
            else
            {
                sourceFolder = Directory.GetCurrentDirectory();
                Console.WriteLine($"No valid source folder supplied. Using current directory: {sourceFolder}");
            }

            // Determine output folder
            if (args.Length >= 2 && Directory.Exists(args[1]))
            {
                outputFolder = args[1];
            }
            else
            {
                outputFolder = Path.Combine(sourceFolder, "Processed");
                Directory.CreateDirectory(outputFolder);
                Console.WriteLine($"Output folder set to: {outputFolder}");
            }

            // Get all Excel files in the source folder (xlsx, xls, xlsb, csv)
            string[] excelFiles = Directory.GetFiles(sourceFolder, "*.*", SearchOption.TopDirectoryOnly);
            var supportedExtensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".csv" };
            int processedCount = 0;

            foreach (string filePath in excelFiles)
            {
                if (Array.IndexOf(supportedExtensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // skip unsupported files

                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Ensure the workbook can handle the shared formula range
                    // Set a generous limit to avoid the MaxRowsOfSharedFormula restriction
                    workbook.Settings.MaxRowsOfSharedFormula = 1000000;

                    // Process each worksheet in the workbook
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        Cells cells = sheet.Cells;

                        // Determine the number of rows to apply the shared formula.
                        // We'll use the maximum of existing data rows and a minimum of 1.
                        int lastDataRow = cells.MaxDataRow; // zero‑based index
                        int totalRows = Math.Max(lastDataRow + 1, 1); // at least one row

                        // Define the shared formula (example: each B column cell equals the A column cell in the same row)
                        string formula = "=A1";

                        // Apply the shared formula starting at B1 and extending down totalRows rows, 1 column wide.
                        // SetSharedFormula will automatically adjust the relative references for each row.
                        cells["B1"].SetSharedFormula(formula, totalRows, 1);
                    }

                    // Build output file name
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + "_shared" + Path.GetExtension(filePath);
                    string outputPath = Path.Combine(outputFolder, outputFileName);

                    // Save the modified workbook
                    workbook.Save(outputPath);
                    Console.WriteLine($"Saved processed file to: {outputPath}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }

            Console.WriteLine($"Batch processing completed. {processedCount} file(s) processed.");
        }
    }
}