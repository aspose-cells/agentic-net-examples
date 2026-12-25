using System;
using System.IO;
using Aspose.Cells;

namespace AdjustFitToPagesWide
{
    class Program
    {
        /// <summary>
        /// Adjusts the worksheet's FitToPagesWide setting based on the number of used columns
        /// divided by a configurable factor.
        /// </summary>
        /// <param name="args">
        /// Expected arguments:
        ///   0 - Path to the input Excel file (required)
        ///   1 - Path to the output Excel file (optional, defaults to "output.xlsx" in the same folder)
        ///   2 - Factor to divide the column count by (optional, defaults to 1)
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate input arguments
                if (args.Length == 0)
                {
                    Console.WriteLine("Usage: AdjustFitToPagesWide <inputFilePath> [outputFilePath] [factor]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                string outputPath = args.Length > 1 && !string.IsNullOrWhiteSpace(args[1])
                    ? args[1]
                    : Path.Combine(Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory,
                                   "output.xlsx");

                // Parse factor; ensure it's a positive integer
                int factor = 1;
                if (args.Length > 2 && int.TryParse(args[2], out int parsedFactor) && parsedFactor > 0)
                {
                    factor = parsedFactor;
                }
                else if (args.Length > 2)
                {
                    Console.WriteLine($"Warning: Invalid factor \"{args[2]}\". Using default factor = 1.");
                }

                // Load workbook
                Workbook workbook = new Workbook(inputPath);
                // For simplicity, adjust the first worksheet; you can extend to all worksheets if needed
                Worksheet worksheet = workbook.Worksheets[0];

                // Determine the number of used columns (0‑based index + 1)
                int maxColumnIndex = worksheet.Cells.MaxColumn; // returns the highest column index that contains data
                int columnCount = maxColumnIndex + 1; // convert to count

                // Compute FitToPagesWide value
                int fitToPagesWide = Math.Max(1, columnCount / factor);
                // If columnCount is not evenly divisible, round up to avoid truncation
                if (columnCount % factor != 0)
                {
                    fitToPagesWide++;
                }

                // Apply the setting
                PageSetup pageSetup = worksheet.PageSetup;
                pageSetup.FitToPagesWide = fitToPagesWide;
                // Setting FitToPagesTall to 0 lets Excel determine the required number of pages tall automatically
                pageSetup.FitToPagesTall = 0;

                // Optional: you may want to turn off scaling (Zoom) to let FitToPagesWide take effect
                pageSetup.Zoom = 100; // 100% (no additional zoom)

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine("Adjustment completed successfully.");
                Console.WriteLine($"Input file          : {inputPath}");
                Console.WriteLine($"Output file         : {outputPath}");
                Console.WriteLine($"Used columns        : {columnCount}");
                Console.WriteLine($"Factor              : {factor}");
                Console.WriteLine($"FitToPagesWide set to: {fitToPagesWide}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}